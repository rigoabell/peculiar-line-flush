// ==UserScript==
// @name         Peculiar Line Flush
// @namespace    peculiar-line-flush
// @version      2.10.23
// @updateURL    https://raw.githubusercontent.com/rigoabell/peculiar-line-flush/main/peculiar-line-flush.user.js
// @downloadURL  https://raw.githubusercontent.com/rigoabell/peculiar-line-flush/main/peculiar-line-flush.user.js
// @description  Scan containers in Tampermonkey. Looks up Peculiar Inventory and saves each operator’s daily dashboard to the Line Flush Records folder. Each container row includes the time it was scanned, and each location has its own sheet. EOL scans also update a day-shift workbook and a night-shift workbook. Status is Good under 3 days, Caution from 3 days until 5, and Alert at 5 days and over. Ask to dropzone can prompt before sending an rcCRetStations tote to dz-P-CR-EOL.
// @author       abelrigm
// @match        *://*/*
// @match        http://*/*
// @match        https://*/*
// @match        https://peculiar-inventory-na.aka.corp.amazon.com/*
// @match        https://aft-aging-inventory.na.aftx.amazonoperations.app/*
// @match        https://aft-aging-inventory.na.aftx.amazonoperations.app/MEM3/*
// @match        https://*.cloudfront.net/idp-selection*
// @match        https://*.federated-auth.aft.a2z.com/*
// @include      /^https:\/\/([^\/]*\.)?maask\.amazonoperations\.com(\/.*)?$/
// @include      /^https:\/\/oidc\.prod\.na\.[^\/]+(\/.*)?$/
// @match        https://qifcr.na.aftx.amazonoperations.app/*
// @match        https://aft-moveapp.na.aftx.amazonoperations.app/*
// @match        https://aft-moveapp.eu.aftx.amazonoperations.app/*
// @match        https://aft-moveapp.fe.aftx.amazonoperations.app/*
// @match        https://menu.na.aft.amazonoperations.app/*
// @include      /^https:\/\/fcmenu-[a-z0-9-]+\.corp\.amazon\.com(\/.*)?$/
// @match        https://fcmenu-iad-regionalized.corp.amazon.com/*
// @match        https://fcmenu-dub-regionalized.corp.amazon.com/*
// @connect      amazon-my.sharepoint.com
// @connect      raw.githubusercontent.com
// @run-at       document-start
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        GM_addValueChangeListener
// @grant        GM_removeValueChangeListener
// @grant        GM_openInTab
// @grant        GM_xmlhttpRequest
// @grant        GM_setClipboard
// @grant        GM_registerMenuCommand
// @grant        unsafeWindow
// @grant        window.close
// ==/UserScript==

/*
  Firefox + Tampermonkey — multi-user Line Flush

  Each operator scans in the panel. Each person gets their own daily file in:
    Documents / IOL Assignments / Line Flush Records
  Example: LineFlush_2026-08-28_abelrigm.xlsx
  A night that runs past midnight keeps that same file until 6:00 AM. At 6:00 AM the next file starts.
  Ask to dropzone is off until it is turned on. The panel remembers that switch and the saved dropzones. When a tote's outer location is rcCRetStations and it has not been dropped at dz-P-CR-EOL, the panel asks every time it is scanned. A check first opens IT Service Login and selects it. If that page does not open the menu, the script opens the MEM3 menu about a second later, types 147, and the site opens the Move App. Every page opened in Firefox is checked. A MAASK or oidc.prod.na login page is sent to the IT Service Login chooser and left there. Other sites are left alone. A Move App tab the user opened stays open after they dropzone a tote themselves. The tab the script opened still closes after its own drop. If the menu asks to continue the current path session, the script opens Yes. Move containers individually then opens job 200.
  The Dashboard sheet matches the Dashboard screen: totals, each location, then each container with its parent, age, status, and scan time. Each location that was scanned also has its own sheet. Status uses the oldest-units age: Good under 3 days, Caution from 3 days until 5, and Alert at 5 days and over.
  EOL scans (EOL 1–6, AR EOL, BIGs EOL) also update a shift workbook. Day is 6:00 AM–5:59 PM in LineFlush_EOL_YYYY-MM-DD_Day.xlsx. Night is 6:00 PM–5:59 AM in LineFlush_EOL_YYYY-MM-DD_Night.xlsx, named for the evening the shift starts. The Summary sheet reads left to right: the whole shift, the halves, the quarters, then the hour windows. Each window shows the EOL and dropzone mix.

  1. Install from the GitHub raw link. Do not paste this file into Tampermonkey.
  2. Open AFT Aging Inventory MEM3, finish Midway, leave that tab open.
  3. Open the SOS folder once in Firefox so Microsoft 365 cookies work.
  4. Scan into the panel box and press Enter. If the dropdown is still Select location, pick a location and that scan continues.
  5. Do not open today’s file in Excel while you are still scanning (it locks).
     If it is open, the panel names that file and waits on RETRY until the save works.
*/

(function () {
  "use strict";

  const VERSION = "2.10.23";
  const UPDATE_URL =
    "https://raw.githubusercontent.com/rigoabell/peculiar-line-flush/main/peculiar-line-flush.user.js";
  const SCRIPT_NAME = "Peculiar Line Flush";
  const OLD_SCRIPT_NAME = "Peculiar Inventory Scan Panel";
  const PECULIAR_URL = "https://aft-aging-inventory.na.aftx.amazonoperations.app/MEM3/overview";
  const MOVE_URL = "https://aft-moveapp.na.aftx.amazonoperations.app/move-container?jobId=200";
  const MENU_URL = "https://menu.na.aft.amazonoperations.app/MEM3";
  const LOGIN_URL = "https://d34wrqb3xn2znf.cloudfront.net/idp-selection?redirect_uri=https%3A%2F%2Fmenu.na.aft.amazonoperations.app%2Fdo%2Fmfa%2Flogin&nonce=5f50a80c5db87e9cc23b0bc2124a6b6de1e21c0b83cd318714aff390c61ec6fb&scope=openid+tenantId%3A1545ed74-d2cd-11ec-9d64-0242ac120002&client_id=fc-menu-prod-na&state&response_type=code&otp&user_code&authorize_url=https%3A%2F%2Fprod.us-east-1.federated-auth.aft.a2z.com%2F1545ed74-d2cd-11ec-9d64-0242ac120002%2Fauthorize&data=%5B%7B%22id%22%3A%22amazon-federate-prod%22%2C%22displayString%22%3A%22IT+Service+Login%22%7D%2C%7B%22id%22%3A%22maask-prod-na%22%2C%22displayString%22%3A%22Login+with+MAASK%22%7D%5D&code_challenge&code_challenge_method&referrer=https%3A%2F%2Fmenu.na.aft.amazonoperations.app%2Fmidway%2Flogin&ui_locales=en_US";
  const SP_SITE = "https://amazon-my.sharepoint.com/personal/abelrigm_amazon_com";
  const SOS_FOLDER =
    "/personal/abelrigm_amazon_com/Documents/IOL Assignments/Line Flush Records";
  const SOS_FOLDER_URL =
    "https://amazon-my.sharepoint.com/personal/abelrigm_amazon_com/Documents/IOL%20Assignments/Line%20Flush%20Records";
  const SHARE_FOLDER_URL =
    "https://amazon-my.sharepoint.com/:f:/p/abelrigm/IgC3aqxdaBJeQoeCFtcSkjRsAcsBA4G40s7Ra0q3aT1adac?e=8GQxFZ";
  const OLD_SOS_FOLDER =
    "/personal/abelrigm_amazon_com/Documents/IOL Assignments/SOS Report Upload Folder";
  const HEARTBEAT_MS = 4000;
  const HEARTBEAT_STALE_MS = 12000;
  const LOOKUP_TIMEOUT_MS = 20000;
  const KEYS = {
    heartbeat: "plf.heartbeat",
    request: "plf.request",
    response: "plf.response",
    session: "plf.sosSession",
    history: "plf.scanHistory",
    locations: "plf.locations",
    location: "plf.location",
    locationIdle: "plf.locationIdle",
    panelSize: "plf.panelSize",
    panelOpen: "plf.panelOpen",
    dropzoneAsk: "plf.dropzoneAsk",
    dropzones: "plf.dropzones",
    dropzoneQueue: "plf.dropzoneQueue",
    dropzoneCursor: "plf.dropzoneCursor",
    dropzoneStatus: "plf.dropzoneStatus",
    dropzoneHeartbeat: "plf.dropzoneScanHeartbeat",
    dropzoneTried: "plf.dropzoneTried",
    dropzoneLanded: "plf.dropzoneLanded",
    dropzoneNudge: "plf.dropzoneNudge",
    dropzoneTrace: "plf.dropzoneTrace",
    moveCheckAt: "plf.moveCheckAt",
    moveChecks: "plf.moveChecks",
  };
  const MOVE_CHECK_MS = 60 * 60 * 1000;
  const IDLE_LOCATION_MS = 10 * 60 * 1000;
  const TOTAL_SHEET = "TOTAL";
  const PRESET_LOCATIONS = [
    "L1 Odd",
    "L1 Even",
    "L2 Odd",
    "L2 Even",
    "L3 Odd",
    "L3 Even",
    "L4 Odd",
    "L4 Even",
    "L7 AR",
    "L8 Odd",
    "L8 Even",
    "AR EOL",
    "BIGs EOL",
    "EOL 1",
    "EOL 2",
    "EOL 3",
    "EOL 4",
    "EOL 5",
    "EOL 6",
  ];
  const EOL_LOCATIONS = ["EOL 1", "EOL 2", "EOL 3", "EOL 4", "EOL 5", "EOL 6", "AR EOL", "BIGs EOL"];
  const EOL_SHIFT_MINUTES = 12 * 60;
  const OTHER_LOCATION = "__other__";
  const HEADERS = [
    "Container ID",
    "Scanned At",
    "Dropped",
    "Scanner",
    "Container Type",
    "Total Units",
    "Oldest Units Age",
    "Parent Container",
    "Parent Type",
    "Grandparent Container",
    "Line Age",
    "FcSku",
    "Quantity",
    "Owner",
    "Disposition",
    "Status",
    "Notes",
  ];

  const host = location.hostname;
  const isPeculiar = /peculiar-inventory|aft-aging-inventory/i.test(host);
  const isMoveApp = /aft-moveapp/i.test(host);
  const isAftMenu = /menu\.na\.aft\.amazonoperations\.app/i.test(host);
  const isFcMenu = /^fcmenu-[a-z0-9-]+\.corp\.amazon\.com$/i.test(host);
  const isLoginChooser = /idp-selection|federated-auth\.aft\.a2z\.com|qifcr\.na\.aftx\.amazonoperations\.app/i.test(location.href);
  const pageWindow = typeof unsafeWindow !== "undefined" ? unsafeWindow : window;
  let isTop = true;
  try {
    isTop = pageWindow.top === pageWindow.self;
  } catch {
    isTop = false;
  }
  if (!globalThis.PLF_TEST && isMaaskLoginPage(location.href)) {
    try { GM_setValue("plf.chooserHold", Date.now()); } catch { /* The chooser still gets this visit. */ }
    try { rememberDropzone({ step: "maask-back", dropzone: LOGIN_URL, detail: location.hostname }); } catch { /* The redirect still runs. */ }
    const openChooser = (target) => {
      try { target.location.replace(LOGIN_URL); }
      catch { target.location.href = LOGIN_URL; }
    };
    if (isTop) openChooser(pageWindow);
    else {
      try { openChooser(pageWindow.top); }
      catch { openChooser(pageWindow); }
    }
    return;
  }
  const onLineFlushSite = isPeculiar || isMoveApp || isAftMenu || isFcMenu || isLoginChooser;
  if (!globalThis.PLF_TEST && !onLineFlushSite) return;
  function patchMoveKeyListeners(win) {
    let proto;
    try {
      proto = win.EventTarget && win.EventTarget.prototype;
    } catch {
      return;
    }
    if (!proto || proto.__plfMovePatched || typeof proto.addEventListener !== "function") return;
    const wrapMap = new WeakMap();
    const origAdd = proto.addEventListener;
    const origRemove = proto.removeEventListener;
    const keyEvents = new Set(["keydown", "keypress", "keyup"]);
    try {
      proto.addEventListener = function(type, listener, options) {
        if (!listener || !keyEvents.has(type)) return origAdd.call(this, type, listener, options);
        let wrapped = wrapMap.get(listener);
        if (!wrapped) {
          wrapped = function(event) {
            try {
              const target = event && event.target;
              if (target && typeof target.closest === "function" && target.closest("#dz-batch-panel, [id^='plf-']")) return;
            } catch {
              /* Deliver the event. */
            }
            if (typeof listener === "function") return listener.apply(this, arguments);
            if (listener && typeof listener.handleEvent === "function") return listener.handleEvent(event);
          };
          try {
            wrapMap.set(listener, wrapped);
          } catch {
            return origAdd.call(this, type, listener, options);
          }
        }
        return origAdd.call(this, type, wrapped, options);
      };
      proto.removeEventListener = function(type, listener, options) {
        const wrapped = listener ? wrapMap.get(listener) : null;
        return origRemove.call(this, type, wrapped || listener, options);
      };
      proto.__plfMovePatched = true;
    } catch {
      /* The page locked its event prototype. The scan still runs. */
    }
  }
  if (isMoveApp && isTop) {
    patchMoveKeyListeners(window);
    try { patchMoveKeyListeners(pageWindow); } catch { /* This frame has no page window. */ }
  }
  let onScanKey = null;
  let restoreScanFocus = null;
  let seenScanStamp = -1;
  let seenScanKey = "";

  function deliverScanKey(e) {
    if (!e || (e.timeStamp === seenScanStamp && e.key === seenScanKey)) return;
    seenScanStamp = e.timeStamp;
    seenScanKey = e.key;
    if (typeof onScanKey === "function") onScanKey(e);
  }

  document.addEventListener("keydown", deliverScanKey, true);
  try {
    pageWindow.addEventListener("keydown", deliverScanKey, true);
  } catch {
    /* The page window is not reachable from this frame. */
  }
  let updateNotice = "";
  let updateNoticeUntil = 0;

  let lastError = "";
  let lastDebug = null;
  let focusNote = "";
  const recent = [];
  const sosCache = { alias: "", day: "", name: "", book: null, records: [] };
  let selectedLocation = "";
  let customLocations = [];
  let lastScanAt = 0;
  let locationPromptOpen = false;
  let digestVal = "";
  let digestExp = 0;
  let scanQueueLen = 0;
  let fileOk = false;

  function clip(s, n) {
    const t = String(s ?? "");
    return t.length > n ? t.slice(0, n) + "…" : t;
  }

  function nowIso() {
    const d = new Date();
    const p = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
  }

  function dayStamp() {
    const d = new Date();
    const p = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
  }

  function sleep(ms) {
    return new Promise((r) => setTimeout(r, ms));
  }

  function nonce() {
    return `${Date.now()}-${Math.random().toString(16).slice(2)}`;
  }

  function cellText(value) {
    if (value == null || value === "") return "";
    return String(value).replace(/\u00a0/g, " ").trim();
  }

  function escapeHtml(s) {
    return String(s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function csvCell(value) {
    const s = String(value ?? "");
    if (/[",\r\n]/.test(s)) return `"${s.replace(/"/g, '""')}"`;
    return s;
  }

  function toCsv(rows) {
    return "\uFEFF" + rows.map((row) => row.map(csvCell).join(",")).join("\r\n") + "\r\n";
  }

  function parseCsv(text) {
    const raw = String(text || "").replace(/^\uFEFF/, "").replace(/\r\n/g, "\n").replace(/\r/g, "\n");
    if (!raw.trim()) return [];
    const rows = [];
    let row = [];
    let cell = "";
    let inQuotes = false;
    for (let i = 0; i < raw.length; i++) {
      const ch = raw[i];
      if (inQuotes) {
        if (ch === '"' && raw[i + 1] === '"') {
          cell += '"';
          i += 1;
        } else if (ch === '"') inQuotes = false;
        else cell += ch;
      } else if (ch === '"') inQuotes = true;
      else if (ch === ",") {
        row.push(cell);
        cell = "";
      } else if (ch === "\n") {
        row.push(cell);
        rows.push(row);
        row = [];
        cell = "";
      } else cell += ch;
    }
    if (cell || row.length) {
      row.push(cell);
      rows.push(row);
    }
    return rows.filter((r) => r.some((c) => String(c).trim()));
  }

  function parseAgeDays(raw) {
    const s = cellText(raw).toLowerCase().replace(/,/g, " ");
    if (!s) return null;
    let days = 0;
    let hit = false;
    const d = s.match(/(\d+(?:\.\d+)?)\s*(?:days?|d)\b/);
    const h = s.match(/(\d+(?:\.\d+)?)\s*(?:hours?|hrs?|h)\b/);
    const m = s.match(/(\d+(?:\.\d+)?)\s*(?:minutes?|mins?|m)\b/);
    if (d) {
      days += Number(d[1]);
      hit = true;
    }
    if (h) {
      days += Number(h[1]) / 24;
      hit = true;
    }
    if (m) {
      days += Number(m[1]) / 1440;
      hit = true;
    }
    if (hit) return days;
    const n = s.match(/^(\d+(?:\.\d+)?)/);
    return n ? Number(n[1]) : null;
  }

  function hslToRgb(h, s, l) {
    const a = s * Math.min(l, 1 - l);
    const f = (n) => {
      const k = (n + h / 30) % 12;
      return l - a * Math.max(Math.min(k - 3, 9 - k, 1), -1);
    };
    return [Math.round(255 * f(0)), Math.round(255 * f(8)), Math.round(255 * f(4))];
  }

  function colorChannels(color) {
    const raw = String(color || "").trim();
    const hex = raw.match(/^#([0-9a-f]{6})$/i);
    if (hex) {
      const n = parseInt(hex[1], 16);
      return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
    }
    const hsl = raw.match(/hsl\(\s*([\d.]+)\s*,\s*([\d.]+)%\s*,\s*([\d.]+)%\s*\)/i);
    if (hsl) return hslToRgb(Number(hsl[1]), Number(hsl[2]) / 100, Number(hsl[3]) / 100);
    return [255, 255, 255];
  }

  function relativeLuminance(color) {
    const linear = colorChannels(color).map((channel) => {
      const s = channel / 255;
      return s <= 0.04045 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4;
    });
    return 0.2126 * linear[0] + 0.7152 * linear[1] + 0.0722 * linear[2];
  }

  function contrastInk(bg) {
    return relativeLuminance(bg) < 0.36 ? "#ffffff" : "#111111";
  }

  function ageTone(days) {
    if (days == null || Number.isNaN(days)) {
      return { bg: "#ffffff", fg: "#111111", border: "#d8dee8", label: "—", pct: 0 };
    }
    const age = Math.max(0, days);
    const h = Math.round(120 * (1 - Math.min(age, 5) / 5));
    const s = 78;
    const l = h > 35 && h < 90 ? 46 : 34;
    const bg = `hsl(${h}, ${s}%, ${l}%)`;
    return {
      bg,
      fg: contrastInk(bg),
      border: `hsl(${h}, ${s}%, ${Math.max(18, l - 14)}%)`,
      label: age >= 5 ? "ALERT" : age >= 3 ? "CAUTION" : "GOOD",
      pct: Math.max(2, Math.min(100, (Math.min(age, 5) / 5) * 100)),
    };
  }

  function ageStatus(ageRaw) {
    const tone = ageTone(parseAgeDays(ageRaw));
    if (tone.label === "ALERT") return "Alert";
    if (tone.label === "CAUTION") return "Caution";
    if (tone.label === "GOOD") return "Good";
    return "No age";
  }

  function unitCount(value) {
    const n = Number(String(value ?? "").replace(/,/g, "").trim());
    return Number.isFinite(n) ? n : 0;
  }

  function formatUnits(n) {
    if (!Number.isFinite(n)) return "0";
    return Number.isInteger(n) ? String(n) : String(Math.round(n * 100) / 100);
  }

  function scanRecord(containerId, result, location, scannedAt) {
    const notFound = result?.error === "NOT_FOUND" || result?.error === "NOT FOUND";
    const ok = Boolean(result?.ok) && !notFound;
    let status = "Error";
    if (ok) status = ageStatus(result?.oldestAge);
    else if (notFound) status = "Not found";
    return {
      location: normalizeLocation(location) || "Unknown",
      parent: cellText(result?.parentContainer) || "(no parent)",
      container: cellText(result?.containerId) || cellText(containerId),
      age: ok ? cellText(result?.oldestAge) : "",
      status,
      units: ok ? cellText(result?.totalUnits) : "",
      scannedAt: cellText(scannedAt),
      outer: cellText(result?.reportedOuter) || outerLocationLabel(result),
      dropped: cellText(result?.dropped),
    };
  }

  function historyRecord(row) {
    if (row?.record?.container) {
      if (row.record.scannedAt || !row.t) return row.record;
      return { ...row.record, scannedAt: cellText(row.t) };
    }
    const result = row?.result || {};
    const notFound = result.error === "NOT_FOUND" || row?.status === "NOT FOUND" || row?.status === "NOT_FOUND";
    const ok = !notFound && (result.ok === true || row?.status === "OK");
    return scanRecord(
      row?.id,
      {
        ok,
        error: notFound ? "NOT_FOUND" : ok ? "" : result.error || row?.status || "ERROR",
        containerId: result.containerId || row?.id,
        oldestAge: result.oldestAge || row?.age || "",
        parentContainer: result.parentContainer || "",
        totalUnits: result.totalUnits || "",
      },
      row?.location || "",
      row?.t || ""
    );
  }

  function emptyTally() {
    return { containers: 0, units: 0, alert: 0, caution: 0, good: 0, noAge: 0, miss: 0, err: 0 };
  }

  function addTally(tally, rec) {
    tally.containers += 1;
    tally.units += unitCount(rec.units);
    if (rec.status === "Alert") tally.alert += 1;
    else if (rec.status === "Caution") tally.caution += 1;
    else if (rec.status === "Good") tally.good += 1;
    else if (rec.status === "No age") tally.noAge += 1;
    else if (rec.status === "Not found") tally.miss += 1;
    else tally.err += 1;
  }

  function summarizeRecords(records) {
    const all = emptyTally();
    const locations = [];
    const byName = new Map();
    for (const rec of records || []) {
      addTally(all, rec);
      const name = rec.location || "Unknown";
      let loc = byName.get(name);
      if (!loc) {
        loc = { name, ...emptyTally() };
        byName.set(name, loc);
        locations.push(loc);
      }
      addTally(loc, rec);
    }
    return { ...all, locations };
  }

  function tallyCells(name, tally) {
    return [
      name,
      formatUnits(tally.containers),
      formatUnits(tally.units),
      formatUnits(tally.alert),
      formatUnits(tally.caution),
      formatUnits(tally.good),
      formatUnits(tally.noAge),
      formatUnits(tally.miss),
      formatUnits(tally.err),
    ];
  }

  function dashboardSheetRows(records) {
    const summary = summarizeRecords(records);
    const rows = [
      ["Today", "Containers", "Units", "Alert", "Caution", "Good", "No age", "Not found", "Errors"],
      tallyCells("Today", summary),
      [],
      ["Location", "Containers", "Units", "Alert", "Caution", "Good", "No age", "Not found", "Errors"],
    ];
    for (const loc of summary.locations) rows.push(tallyCells(loc.name, loc));
    rows.push([]);
    rows.push(["Location", "Parent", "Container", "Age", "Status", "Units", "Scanned At", "Dropped"]);
    for (const rec of records || []) {
      rows.push([
        rec.location,
        rec.parent,
        rec.container,
        rec.age,
        rec.status,
        rec.units,
        rec.scannedAt || "",
        rec.dropped || "",
      ]);
    }
    return rows;
  }

  function recordsFromLegacy(book) {
    const records = [];
    for (const sheet of book?.sheets || []) {
      if (String(sheet.name || "").toLowerCase() === TOTAL_SHEET.toLowerCase()) continue;
      const header = sheet.rows?.[0] || [];
      if (cellText(header[0]) !== "Container ID") continue;
      const col = (name) => header.findIndex((cell) => cellText(cell) === name);
      const idCol = col("Container ID");
      const unitCol = col("Total Units");
      const ageCol = col("Oldest Units Age");
      const parentCol = col("Parent Container");
      const statusCol = col("Status");
      const timeCol = col("Scanned At");
      const droppedCol = col("Dropped");
      for (const row of sheet.rows.slice(1)) {
        const container = cellText(row[idCol]);
        const rawStatus = cellText(row[statusCol]);
        if (!container || !rawStatus) continue;
        let status = "Error";
        if (rawStatus === "OK") status = ageStatus(row[ageCol]);
        else if (rawStatus === "NOT FOUND" || rawStatus === "NOT_FOUND") status = "Not found";
        records.push({
          location: sheet.name || "Unknown",
          parent: cellText(row[parentCol]) || "(no parent)",
          container,
          age: rawStatus === "OK" ? cellText(row[ageCol]) : "",
          status,
          units: rawStatus === "OK" ? cellText(row[unitCol]) : "",
          scannedAt: timeCol >= 0 ? cellText(row[timeCol]) : "",
          dropped: droppedCol >= 0 ? cellText(row[droppedCol]) : "",
        });
      }
    }
    return records;
  }

  function recordsFromDetailSheet(sheet) {
    const rows = sheet?.rows || [];
    const start = rows.findIndex((row) => row[0] === "Location" && row[1] === "Parent" && row[2] === "Container");
    if (start < 0) return null;
    const header = rows[start];
    const scannedCol = header.findIndex((cell) => cellText(cell) === "Scanned At");
    const droppedCol = header.findIndex((cell) => cellText(cell) === "Dropped");
    const records = [];
    for (const row of rows.slice(start + 1)) {
      const container = cellText(row[2]);
      if (!container) continue;
      records.push({
        location: cellText(row[0]) || "Unknown",
        parent: cellText(row[1]) || "(no parent)",
        container,
        age: cellText(row[3]),
        status: cellText(row[4]) || "Error",
        units: cellText(row[5]),
        scannedAt: scannedCol >= 0 ? cellText(row[scannedCol]) : "",
        outer: cellText(row[1]) || "",
        dropped: droppedCol >= 0 ? cellText(row[droppedCol]) : "",
      });
    }
    return records;
  }

  function recordsFromBook(book) {
    const sheets = book?.sheets || [];
    const dashboard = sheets.find((sheet) => String(sheet.name || "").toLowerCase() === "dashboard");
    if (dashboard) {
      const records = recordsFromDetailSheet(dashboard);
      if (records) return records;
    }
    const combined = [];
    let found = false;
    for (const sheet of sheets) {
      if (String(sheet.name || "").toLowerCase() === "dashboard") continue;
      const records = recordsFromDetailSheet(sheet);
      if (!records) continue;
      found = true;
      combined.push(...records);
    }
    if (found) return combined;
    return recordsFromLegacy(book);
  }

  function sameScanBody(a, b) {
    const locOk = a.location === b.location || a.location === "Unknown" || b.location === "Unknown";
    return (
      locOk &&
      a.parent === b.parent &&
      a.container === b.container &&
      a.age === b.age &&
      a.status === b.status &&
      String(a.units) === String(b.units)
    );
  }

  function mergeRecords(fileRecords, localRecords) {
    const next = (fileRecords || []).map((rec) => ({ ...rec }));
    const usedFile = new Set();
    const usedLocal = new Set();
    const locals = localRecords || [];
    const takeFile = (pred) => next.findIndex((rec, i) => !usedFile.has(i) && pred(rec));

    for (let i = 0; i < locals.length; i++) {
      const local = locals[i];
      if (!local?.scannedAt) continue;
      const idx = takeFile((rec) => rec.scannedAt === local.scannedAt && sameScanBody(rec, local));
      if (idx < 0) continue;
      usedFile.add(idx);
      usedLocal.add(i);
    }

    for (let i = 0; i < locals.length; i++) {
      if (usedLocal.has(i)) continue;
      const local = locals[i];
      const idx = takeFile((rec) => !rec.scannedAt && sameScanBody(rec, local));
      if (idx < 0) continue;
      if (local?.scannedAt) next[idx].scannedAt = local.scannedAt;
      usedFile.add(idx);
      usedLocal.add(i);
    }

    const extras = [];
    for (let i = 0; i < locals.length; i++) {
      if (!usedLocal.has(i)) extras.push(locals[i]);
    }
    return next.concat(extras);
  }

  function fileRecordsWithScanTimes(records, history, pending) {
    const locals = [];
    let skippedPending = false;
    const chronological = history || [];
    for (let i = chronological.length - 1; i >= 0; i--) {
      const local = chronological[i];
      if (!local?.scannedAt) continue;
      if (
        !skippedPending &&
        pending?.scannedAt &&
        local.scannedAt === pending.scannedAt &&
        sameScanBody(local, pending)
      ) {
        skippedPending = true;
        continue;
      }
      locals.push(local);
    }
    locals.reverse();
    return mergeRecords(records, locals).slice(0, (records || []).length);
  }

  function stripBracketText(value) {
    return cellText(value).replace(/\s*\[[^\]]*\]/g, "").replace(/\s+/g, " ").trim();
  }

  function outerLocationLabel(result) {
    return stripBracketText(result?.outerLocation || result?.parentContainer || "");
  }

  function splitIdType(raw) {
    const s = cellText(raw);
    const m = s.match(/^(\S+)\s*\[([^\]]+)\]\s*$/);
    if (m) return { id: m[1], type: m[2] };
    if (/^none$/i.test(s)) return { id: "", type: "" };
    return { id: s, type: "" };
  }

  function idsMatch(a, b) {
    return cellText(a).toLowerCase() === cellText(b).toLowerCase();
  }

  function textHasId(text, id) {
    const needle = cellText(id).toLowerCase();
    return Boolean(needle) && String(text || "").toLowerCase().includes(needle);
  }

  function fieldLine(text, label) {
    const escaped = label.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const withColon = new RegExp("^" + escaped + "\\s*:\\s*(.*)$", "i");
    const sameLine = new RegExp("^" + escaped + "\\s+(\\S.*)$", "i");
    const labelOnly = new RegExp("^" + escaped + "\\s*:?\\s*$", "i");
    const lines = String(text || "")
      .split(/\n/)
      .map((l) => l.replace(/\u00a0/g, " ").trim());
    for (let i = 0; i < lines.length; i++) {
      const colon = lines[i].match(withColon);
      if (colon && colon[1]) return colon[1].trim();
      const same = lines[i].match(sameLine);
      if (same && same[1] && !labelOnly.test(lines[i])) return same[1].trim();
      if (labelOnly.test(lines[i])) {
        for (let j = i + 1; j < lines.length; j++) {
          if (lines[j]) return lines[j];
        }
      }
    }
    return "";
  }

  function parseInventoryLine(line) {
    const raw = cellText(line);
    if (raw.includes("\t")) {
      const parts = raw.split("\t").map((p) => p.trim());
      if (parts.length >= 5 && /^\d+$/.test(parts[2])) {
        return {
          age: parts[0],
          fcSku: parts[1],
          quantity: parts[2],
          owner: parts[3],
          disposition: parts[4],
        };
      }
    }
    const parts = raw.split(/\s+/);
    if (parts.length < 5) return null;
    const disposition = parts.pop();
    const owner = parts.pop();
    const quantity = parts.pop();
    const fcSku = parts.pop();
    const age = parts.join(" ");
    if (!/^\d+$/.test(quantity)) return null;
    if (/^showing$/i.test(age) || /^filter:?$/i.test(age) || /^age$/i.test(age)) return null;
    return { age, fcSku, quantity, owner, disposition };
  }

  function parseInventory(text) {
    const lines = String(text || "")
      .split(/\n/)
      .map((l) => l.replace(/\u00a0/g, " ").trim())
      .filter(Boolean);
    const idx = lines.findIndex((l) => /FcSku/i.test(l) && /Disposition/i.test(l));
    if (idx < 0) return [];
    const rows = [];
    for (let i = idx + 1; i < lines.length; i++) {
      const line = lines[i];
      if (/^Showing\b/i.test(line) || /^Previous\b/i.test(line) || /^Next\b/i.test(line) || /^Filter:?$/i.test(line)) break;
      if (/FcSku/i.test(line) && /Disposition/i.test(line)) continue;
      const row = parseInventoryLine(line);
      if (row) rows.push(row);
    }
    return rows;
  }

  function parseDetailsText(text) {
    const t = String(text || "");
    const container = splitIdType(fieldLine(t, "Container ID") || fieldLine(t, "Container details") || "");
    const parent = splitIdType(fieldLine(t, "Parent Container"));
    const grandRaw = fieldLine(t, "Grandparent Container");
    const grand = /^none$/i.test(grandRaw) ? { id: "", type: "" } : splitIdType(grandRaw);
    const inventory = parseInventory(t);
    const headerId = splitIdType(
      (t.split(/\n/).map((l) => l.trim()).find((l) => /\[[A-Z0-9_]+\]/.test(l)) || "")
    );
    const oldestAge = fieldLine(t, "Oldest Units Age") || inventory[0]?.age || "";
    const totalUnits = fieldLine(t, "Total units") || inventory.reduce((n, r) => n + Number(r.quantity || 0), 0) || "";
    const outerRaw = fieldLine(t, "Outer Location") || fieldLine(t, "Outer location");
    const found = Boolean(oldestAge || inventory.length);
    return {
      ok: found,
      containerId: container.id || headerId.id,
      containerType: container.type || headerId.type,
      totalUnits: String(totalUnits),
      oldestAge,
      parentContainer: parent.id,
      parentType: parent.type,
      grandparent: grand.id,
      outerLocation: stripBracketText(outerRaw || parent.id),
      inventory,
      raw: t,
    };
  }

  function docsToSearch(rootDoc) {
    const docs = [];
    const add = (doc) => {
      if (!doc || docs.includes(doc)) return;
      docs.push(doc);
      let frames = [];
      try {
        frames = doc.querySelectorAll("iframe, frame");
      } catch {
        return;
      }
      frames.forEach((frame) => {
        try {
          add(frame.contentDocument);
        } catch {
          /* A cross-origin frame has its own copy of this script. */
        }
      });
    };
    add(rootDoc || document);
    return docs;
  }

  function findSearchInput() {
    for (const doc of docsToSearch()) {
      const input = doc.querySelector("#searchContainerInput");
      if (input) return input;
    }
    return null;
  }

  function popoverRoots() {
    const seen = new Set();
    const out = [];
    const add = (n) => {
      if (!n || seen.has(n) || !isShown(n)) return;
      seen.add(n);
      out.push(n);
    };
    for (const doc of docsToSearch()) {
      doc.querySelectorAll(".a-popover-inner, .a-popover-content, [id^='a-popover-content']").forEach(add);
      doc.querySelectorAll(".a-popover:not(.a-hidden), [id^='a-popover']:not(.a-hidden)").forEach(add);
    }
    return out;
  }

  function isShown(el) {
    if (!(el instanceof Element)) return false;
    if (el.closest(".a-hidden")) return false;
    const r = el.getBoundingClientRect();
    return r.width > 8 && r.height > 8;
  }

  function isNoRecord(text) {
    return /no record found|no records found|not found|no inventory|does not exist|could not|internal failure/i.test(text);
  }

  function scrapePopoverFor(containerId) {
    const want = cellText(containerId);
    let best = { ok: false, error: "NO_POPOVER" };
    for (const root of popoverRoots()) {
      const t = root.innerText || "";
      if (t.length < 12) continue;
      const hasAge = /Oldest Units Age|Total units/i.test(t);
      const hasDetails = hasAge || /Container details/i.test(t);
      if (isNoRecord(t) && !hasAge) {
        if (best.error !== "NOT_FOUND" || t.length > cellText(best.raw).length) {
          best = { ok: false, error: "NOT_FOUND", raw: t, containerId: want };
        }
        continue;
      }
      if (best.error === "NOT_FOUND") continue;
      if (hasDetails && (!want || textHasId(t, want))) {
        const parsed = parseDetailsText(t);
        if (parsed.oldestAge || (parsed.inventory && parsed.inventory.length)) {
          parsed.ok = true;
          parsed.containerId = want || parsed.containerId;
          parsed.error = "";
          return parsed;
        }
        best = { ok: false, error: "PENDING", raw: t };
        continue;
      }
      if (hasDetails && want && !textHasId(t, want)) {
        if (cellText(t).toLowerCase() === "container details" && best.raw) continue;
        best = { ok: false, error: "STALE", raw: t };
      }
    }
    return best;
  }

  function setInputValue(el, value) {
    const view = el.ownerDocument?.defaultView || pageWindow;
    const desc = Object.getOwnPropertyDescriptor(view.HTMLInputElement.prototype, "value");
    if (desc?.set) desc.set.call(el, value);
    else el.value = value;
    try {
      el.dispatchEvent(new view.InputEvent("input", { bubbles: true, data: value, inputType: "insertText" }));
    } catch {
      el.dispatchEvent(new view.Event("input", { bubbles: true }));
    }
    el.dispatchEvent(new view.Event("change", { bubbles: true }));
  }

  function releasePageButton(doc) {
    const active = doc?.activeElement;
    if (!(active instanceof HTMLElement) || active === document.body) return;
    if (active.id === "searchContainerInput" || active.closest?.("#searchContainerButton")) active.blur();
  }

  function submitPeculiarSearch(containerId) {
    const pecInput = findSearchInput();
    if (!pecInput) throw new Error("Peculiar search box not found. Open MEM3 overview or Reverse Logistics.");
    const doc = pecInput.ownerDocument;
    const view = doc.defaultView || pageWindow;
    setInputValue(pecInput, containerId);
    const submit =
      doc.querySelector("#searchContainerButton input.a-button-input") ||
      doc.querySelector("#searchContainerButton .a-button-input") ||
      doc.querySelector("#searchContainerButton");
    if (cellText(pecInput.value) !== cellText(containerId)) setInputValue(pecInput, containerId);
    if (submit) submit.click();
    else pecInput.dispatchEvent(new view.KeyboardEvent("keydown", { key: "Enter", keyCode: 13, bubbles: true }));
    pecInput.blur();
    if (submit instanceof HTMLElement) submit.blur();
    releasePageButton(doc);
    if (typeof restoreScanFocus === "function") restoreScanFocus();
  }

  function popoverStillShell(result, containerId) {
    const raw = cellText(result?.raw);
    if (!raw) return true;
    if (isNoRecord(raw)) return false;
    if (/Oldest Units Age|Total units/i.test(raw)) return false;
    return !textHasId(raw, containerId) || raw.length < 80;
  }

  function waitForPopover(containerId, ms) {
    return new Promise((resolve) => {
      let finished = false;
      let notFoundSince = 0;
      let retried = false;
      const started = Date.now();
      const finish = (result) => {
        if (finished) return;
        finished = true;
        clearInterval(poll);
        clearTimeout(timer);
        resolve(result);
      };
      const check = () => {
        const result = scrapePopoverFor(containerId);
        if (result.ok) {
          finish(result);
          return;
        }
        if (result.error === "NOT_FOUND") {
          if (!notFoundSince) notFoundSince = Date.now();
          if (Date.now() - notFoundSince >= 600) finish(result);
          return;
        }
        notFoundSince = 0;
        if (!retried && Date.now() - started > 1500 && popoverStillShell(result, containerId)) {
          retried = true;
          try {
            submitPeculiarSearch(containerId);
          } catch {
            /* The first click already ran. Keep waiting for the popover. */
          }
        }
      };
      const poll = setInterval(check, 80);
      const timer = setTimeout(() => {
        const last = scrapePopoverFor(containerId);
        finish(last.ok ? last : { ok: false, error: "TIMEOUT", raw: last.raw || "" });
      }, ms);
      check();
    });
  }

  let pecLock = Promise.resolve();
  async function searchPeculiarNow(containerId) {
    const t0 = Date.now();
    submitPeculiarSearch(containerId);
    const result = await waitForPopover(containerId, 12000);
    result.lookupMs = Date.now() - t0;
    return result;
  }

  function searchPeculiar(containerId) {
    const job = pecLock.then(
      () => searchPeculiarNow(containerId),
      () => searchPeculiarNow(containerId)
    );
    pecLock = job.then(
      () => undefined,
      () => undefined
    );
    return job;
  }

  function peculiarFresh() {
    if (isPeculiar && findSearchInput()) return true;
    const t = Number(GM_getValue(KEYS.heartbeat, 0)) || 0;
    return Date.now() - t < HEARTBEAT_STALE_MS;
  }

  function requestLookup(containerId) {
    return new Promise((resolve, reject) => {
      const id = nonce();
      let done = false;
      const timer = setTimeout(() => {
        if (done) return;
        done = true;
        reject(new Error("Peculiar tab is not listening. Open Peculiar, finish Midway, leave it open."));
      }, LOOKUP_TIMEOUT_MS);
      const listenId = GM_addValueChangeListener(KEYS.response, (_n, _o, res) => {
        if (!res || res.nonce !== id || done) return;
        done = true;
        clearTimeout(timer);
        try {
          GM_removeValueChangeListener(listenId);
        } catch {
          /* ignore */
        }
        resolve(res.result || { ok: false, error: "EMPTY" });
      });
      GM_setValue(KEYS.request, { nonce: id, containerId, t: Date.now() });
    });
  }

  async function lookup(containerId) {
    if (isPeculiar) return searchPeculiar(containerId);
    return requestLookup(containerId);
  }

  function gmReq(url, opts = {}) {
    return new Promise((resolve, reject) => {
      const req = {
        method: opts.method || "GET",
        url,
        headers: opts.headers || {},
        data: opts.body,
        anonymous: opts.anonymous === true,
        onload: (res) => resolve(res),
        onerror: () => reject(new Error("Network error talking to SharePoint.")),
        ontimeout: () => reject(new Error("SharePoint timed out.")),
      };
      if (opts.responseType) req.responseType = opts.responseType;
      if (opts.binary) req.binary = true;
      if (opts.timeout) req.timeout = opts.timeout;
      GM_xmlhttpRequest(req);
    });
  }

  async function spJson(url, opts = {}) {
    const headers = Object.assign(
      { Accept: "application/json;odata=nometadata" },
      opts.headers || {}
    );
    const res = await gmReq(url, { ...opts, headers });
    let json = null;
    try {
      json = res.responseText ? JSON.parse(res.responseText) : null;
    } catch {
      json = { raw: clip(res.responseText, 240) };
    }
    if (res.status < 200 || res.status >= 300) {
      const msg =
        (typeof json?.error?.message === "string" && json.error.message) ||
        json?.error?.message?.value ||
        json?.["odata.error"]?.message?.value ||
        json?.raw ||
        res.statusText ||
        String(res.status);
      lastError = `${res.status} ${typeof msg === "string" ? msg : JSON.stringify(msg)}`;
      const err = new Error(lastError);
      if (isAccessDenied(res.status, lastError)) err.code = "ACCESS_DENIED";
      throw err;
    }
    return json;
  }

  async function digest() {
    if (digestVal && Date.now() < digestExp) return digestVal;
    const json = await spJson(`${SP_SITE}/_api/contextinfo`, { method: "POST" });
    digestVal = json.FormDigestValue || json.GetContextWebInformation?.FormDigestValue;
    digestExp = Date.now() + 18 * 60 * 1000;
    return digestVal;
  }

  function aliasFromLogin(login) {
    const s = String(login || "");
    const mail = s.match(/([a-z0-9._-]+)@/i);
    if (mail) return mail[1].toLowerCase();
    const tail = s.split("|").pop() || s;
    return tail.replace(/[^a-z0-9._-]/gi, "").slice(0, 32) || "operator";
  }

  async function currentAlias() {
    const cached = GM_getValue(KEYS.session, null);
    if (cached?.alias && cached.day === dayStamp()) return cached.alias;
    const user = await spJson(`${SP_SITE}/_api/web/currentuser?$select=Title,LoginName,Email,UserPrincipalName`);
    const alias = aliasFromLogin(user.UserPrincipalName || user.Email || user.LoginName);
    return alias;
  }

  function normalizeLocation(value) {
    return String(value || "")
      .replace(/[\u0000-\u001f]/g, "")
      .replace(/[:\\/?*\[\]]/g, " ")
      .replace(/\s+/g, " ")
      .trim()
      .slice(0, 31);
  }

  function loadCustomLocations() {
    try {
      const raw = GM_getValue(KEYS.locations, []);
      if (!Array.isArray(raw)) return [];
      const seen = new Set(PRESET_LOCATIONS.map((name) => name.toLowerCase()));
      const out = [];
      for (const item of raw) {
        const name = normalizeLocation(item);
        const key = name.toLowerCase();
        if (!name || seen.has(key)) continue;
        seen.add(key);
        out.push(name);
      }
      return out;
    } catch {
      return [];
    }
  }

  function saveCustomLocations() {
    GM_setValue(KEYS.locations, customLocations);
  }

  function allLocations() {
    return [...PRESET_LOCATIONS, ...customLocations];
  }

  function loadSelectedLocation() {
    const saved = normalizeLocation(GM_getValue(KEYS.location, ""));
    return allLocations().find((name) => name.toLowerCase() === saved.toLowerCase()) || "";
  }

  function saveSelectedLocation() {
    GM_setValue(KEYS.location, selectedLocation);
  }

  function fileDate(at) {
    const clock = scanClock(cellText(at) || nowIso());
    if (!clock) return dayStamp();
    if (clock.minutes < 6 * 60) return previousDate(clock.date);
    return clock.date;
  }

  function fileNameFor(alias) {
    return `LineFlush_${fileDate()}_${alias}.xlsx`;
  }

  function csvNameFor(alias) {
    return `LineFlush_${fileDate()}_${alias}.csv`;
  }

  function filePathFor(name) {
    return `${SOS_FOLDER}/${name}`;
  }

  function quotePath(path) {
    return String(path || "").replace(/'/g, "''");
  }

  function spFolderUrl(query) {
    const q = query ? `${query}&` : "";
    return `${SP_SITE}/_api/web/GetFolderByServerRelativeUrl(@p)?${q}@p='${quotePath(SOS_FOLDER)}'`;
  }

  function spFileUrl(path, extra) {
    return `${SP_SITE}/_api/web/GetFileByServerRelativeUrl(@p)${extra || ""}?@p='${quotePath(path)}'`;
  }

  async function folderExists(path) {
    const res = await gmReq(`${SP_SITE}/_api/web/GetFolderByServerRelativeUrl(@p)?@p='${quotePath(path)}'`, {
      headers: { Accept: "application/json;odata=nometadata" },
    });
    return res.status >= 200 && res.status < 300;
  }

  async function createFolder(path) {
    const d = await digest();
    const res = await gmReq(`${SP_SITE}/_api/web/folders`, {
      method: "POST",
      headers: {
        Accept: "application/json;odata=nometadata",
        "Content-Type": "application/json;odata=nometadata",
        "X-RequestDigest": d,
      },
      body: JSON.stringify({ ServerRelativeUrl: path }),
    });
    if (res.status === 409) return;
    if (res.status >= 200 && res.status < 300) return;
    lastError = `${res.status} ${clip(res.responseText, 180)}`;
    throw new Error(lastError);
  }

  function childFoldersOfDocuments(fullPath) {
    const lower = fullPath.toLowerCase();
    const needle = "/documents/";
    const idx = lower.indexOf(needle);
    if (idx < 0) return [fullPath];
    const root = fullPath.slice(0, idx + "/Documents".length);
    const rest = fullPath.slice(idx + needle.length).split("/").filter(Boolean);
    const out = [];
    let acc = root;
    for (const seg of rest) {
      acc += "/" + seg;
      out.push(acc);
    }
    return out;
  }

  async function ensureFolderPath(path) {
    if (await folderExists(path)) return;
    for (const p of childFoldersOfDocuments(path)) {
      if (await folderExists(p)) continue;
      await createFolder(p);
    }
    if (!(await folderExists(path))) {
      throw new Error("Could not create the Line Flush Records folder. Create it in SharePoint, then refresh.");
    }
  }

  async function assertSosFolder() {
    try {
      await spJson(spFolderUrl());
      return;
    } catch (err) {
      if (!/404|File Not Found|DirectoryNotFound/i.test(String(err.message || err))) throw err;
    }
    await ensureFolderPath(SOS_FOLDER);
    lastError = "";
  }

  const CRC_TABLE = (() => {
    const table = new Uint32Array(256);
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      table[n] = c >>> 0;
    }
    return table;
  })();

  function crc32(bytes) {
    let crc = 0xffffffff;
    for (let i = 0; i < bytes.length; i++) crc = CRC_TABLE[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  }

  function u16(view, offset, value) {
    view.setUint16(offset, value, true);
  }

  function u32(view, offset, value) {
    view.setUint32(offset, value, true);
  }

  function bytesToBinaryString(bytes) {
    let out = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      out += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return out;
  }

  function concatBytes(parts) {
    const total = parts.reduce((sum, part) => sum + part.length, 0);
    const out = new Uint8Array(total);
    let offset = 0;
    for (const part of parts) {
      out.set(part, offset);
      offset += part.length;
    }
    return out;
  }

  async function deflateRaw(bytes) {
    if (typeof CompressionStream !== "function") return null;
    const stream = new Blob([bytes]).stream().pipeThrough(new CompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function zipStore(files) {
    const encoder = new TextEncoder();
    const locals = [];
    const centrals = [];
    let offset = 0;
    for (const file of files) {
      const name = encoder.encode(file.name);
      const data = file.data instanceof Uint8Array ? file.data : encoder.encode(String(file.data));
      const crc = crc32(data);
      let method = 0;
      let stored = data;
      const compressed = await deflateRaw(data);
      if (compressed && compressed.length < data.length) {
        method = 8;
        stored = compressed;
      }
      const local = new Uint8Array(30 + name.length);
      const localView = new DataView(local.buffer);
      u32(localView, 0, 0x04034b50);
      u16(localView, 4, 20);
      u16(localView, 8, method);
      u32(localView, 14, crc);
      u32(localView, 18, stored.length);
      u32(localView, 22, data.length);
      u16(localView, 26, name.length);
      local.set(name, 30);
      const central = new Uint8Array(46 + name.length);
      const centralView = new DataView(central.buffer);
      u32(centralView, 0, 0x02014b50);
      u16(centralView, 4, 20);
      u16(centralView, 6, 20);
      u16(centralView, 10, method);
      u32(centralView, 16, crc);
      u32(centralView, 20, stored.length);
      u32(centralView, 24, data.length);
      u16(centralView, 28, name.length);
      u32(centralView, 42, offset);
      central.set(name, 46);
      locals.push(local, stored);
      centrals.push(central);
      offset += local.length + stored.length;
    }
    const centralBytes = concatBytes(centrals);
    const end = new Uint8Array(22);
    const endView = new DataView(end.buffer);
    u32(endView, 0, 0x06054b50);
    u16(endView, 8, files.length);
    u16(endView, 10, files.length);
    u32(endView, 12, centralBytes.length);
    u32(endView, 16, offset);
    return concatBytes([...locals, centralBytes, end]);
  }

  function xmlEscape(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function xmlUnescape(value) {
    return String(value || "")
      .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
      .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(parseInt(n, 16)))
      .replace(/&lt;/g, "<")
      .replace(/&gt;/g, ">")
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&amp;/g, "&");
  }

  function xmlAttr(chunk, name) {
    const match = chunk.match(new RegExp("(?:^|\\s)" + name.replace(/[.*+?^${}()|[\]\\:]/g, "\\$&") + '="([^"]*)"'));
    return match ? match[1] : "";
  }

  function colLetters(index) {
    let n = index + 1;
    let out = "";
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function colIndex(ref) {
    const letters = String(ref || "").match(/[A-Z]+/i);
    if (!letters) return 0;
    let n = 0;
    for (const ch of letters[0].toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n - 1;
  }

  function fillStyleIndex(value) {
    if (value === "Alert") return 1;
    if (value === "Caution") return 2;
    if (value === "Good") return 3;
    return 0;
  }

  function sharedStrings(sheets) {
    const index = new Map();
    const values = [];
    let count = 0;
    const idOf = (value) => {
      const text = String(value);
      let id = index.get(text);
      if (id == null) {
        id = values.length;
        index.set(text, id);
        values.push(text);
      }
      count += 1;
      return id;
    };
    return { idOf, values, get count() { return count; } };
  }

  function sharedStringsXml(table) {
    const items = table.values
      .map((value) => `<si><t xml:space="preserve">${xmlEscape(value)}</t></si>`)
      .join("");
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${table.count}" uniqueCount="${table.values.length}">${items}</sst>`;
  }

  function rowStyle(kind, value) {
    if (kind === "title") return 4;
    if (kind === "header") return 5;
    if (kind === "band0" || kind === "band1") {
      const status = fillStyleIndex(value);
      if (status) return status;
      return kind === "band0" ? 6 : 7;
    }
    return fillStyleIndex(value);
  }

  function sheetXml(sheet, idOf) {
    const rows = sheet.rows || [];
    const kinds = sheet.kinds || [];
    const body = rows
      .map((row, rowIndex) => {
        const kindRow = kinds[rowIndex];
        const width = Math.max(row.length, Array.isArray(kindRow) ? kindRow.length : 0);
        const cells = [];
        for (let col = 0; col < width; col++) {
          const value = row[col];
          const kind = Array.isArray(kindRow) ? kindRow[col] || "" : kindRow || "";
          const style = rowStyle(kind, value);
          const blank = value == null || value === "";
          if (blank && !style) continue;
          const ref = `${colLetters(col)}${rowIndex + 1}`;
          const painted = style ? ` s="${style}"` : "";
          cells.push(blank ? `<c r="${ref}"${painted}/>` : `<c r="${ref}"${painted} t="s"><v>${idOf(value)}</v></c>`);
        }
        const tall = (Array.isArray(kindRow) ? kindRow.includes("title") : kindRow === "title")
          ? ` ht="22" customHeight="1"`
          : "";
        return `<row r="${rowIndex + 1}"${tall}>${cells.join("")}</row>`;
      })
      .join("");
    const widths = sheet.widths || [];
    const cols = widths.length
      ? `<cols>${widths
          .map((width, index) => `<col min="${index + 1}" max="${index + 1}" width="${width}" customWidth="1"/>`)
          .join("")}</cols>`
      : "";
    const merges = sheet.merges || [];
    const mergeXml = merges.length
      ? `<mergeCells count="${merges.length}">${merges.map((ref) => `<mergeCell ref="${xmlEscape(ref)}"/>`).join("")}</mergeCells>`
      : "";
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">${cols}<sheetData>${body}</sheetData>${mergeXml}</worksheet>`;
  }

  async function workbookBytes(book) {
    const sheets = book.sheets.length ? book.sheets : [{ name: "Scans", rows: [HEADERS.slice()] }];
    const strings = sharedStrings(sheets);
    const sheetFiles = sheets.map((sheet, index) => ({
      name: `xl/worksheets/sheet${index + 1}.xml`,
      data: sheetXml(sheet, strings.idOf),
    }));
    const sheetTags = sheets
      .map(
        (sheet, index) =>
          `<sheet name="${xmlEscape(sheet.name)}" sheetId="${index + 1}" r:id="rId${index + 1}"/>`
      )
      .join("");
    const sheetRels = sheets
      .map(
        (_, index) =>
          `<Relationship Id="rId${index + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${index + 1}.xml"/>`
      )
      .join("");
    const overrides = sheets
      .map(
        (_, index) =>
          `<Override PartName="/xl/worksheets/sheet${index + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`
      )
      .join("");
    const files = [
      {
        name: "[Content_Types].xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>${overrides}</Types>`,
      },
      {
        name: "_rels/.rels",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      },
      {
        name: "xl/workbook.xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheetTags}</sheets></workbook>`,
      },
      {
        name: "xl/_rels/workbook.xml.rels",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheetRels}<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rIdShared" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`,
      },
      {
        name: "xl/styles.xml",
        data: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="4"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="11"/><color rgb="FF111111"/><name val="Calibri"/></font><font><b/><sz val="14"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font></fonts><fills count="9"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFB42318"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF5C518"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF0D7A3F"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1B3A4B"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD6DCE4"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFD9E8F5"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFF4F1EA"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="8"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="3" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="1" fillId="4" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="3" fillId="5" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="2" fillId="6" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="7" borderId="0" xfId="0" applyFont="1" applyFill="1"/><xf numFmtId="0" fontId="0" fillId="8" borderId="0" xfId="0" applyFont="1" applyFill="1"/></cellXfs></styleSheet>`,
      },
      {
        name: "xl/sharedStrings.xml",
        data: sharedStringsXml(strings),
      },
      ...sheetFiles,
    ];
    return await zipStore(files);
  }

  async function inflateRaw(bytes) {
    if (typeof DecompressionStream !== "function") {
      throw new Error("Today's workbook was resaved by Excel. Close it, then scan again.");
    }
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }

  async function unzip(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    let eocd = -1;
    const min = Math.max(0, bytes.length - 22 - 65535);
    for (let i = bytes.length - 22; i >= min; i--) {
      if (view.getUint32(i, true) === 0x06054b50) {
        eocd = i;
        break;
      }
    }
    if (eocd < 0) throw new Error("Today's workbook could not be read.");
    const count = view.getUint16(eocd + 10, true);
    let cursor = view.getUint32(eocd + 16, true);
    const decoder = new TextDecoder();
    const files = {};
    for (let i = 0; i < count; i++) {
      if (view.getUint32(cursor, true) !== 0x02014b50) throw new Error("Today's workbook could not be read.");
      const method = view.getUint16(cursor + 10, true);
      const compSize = view.getUint32(cursor + 20, true);
      const nameLen = view.getUint16(cursor + 28, true);
      const extraLen = view.getUint16(cursor + 30, true);
      const commentLen = view.getUint16(cursor + 32, true);
      const localOffset = view.getUint32(cursor + 42, true);
      const name = decoder.decode(bytes.subarray(cursor + 46, cursor + 46 + nameLen));
      const localNameLen = view.getUint16(localOffset + 26, true);
      const localExtraLen = view.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + localNameLen + localExtraLen;
      let data = bytes.subarray(dataStart, dataStart + compSize);
      if (method === 8) data = await inflateRaw(data);
      else if (method !== 0) throw new Error("Today's workbook uses a compression Line Flush cannot read.");
      files[name] = data;
      cursor += 46 + nameLen + extraLen + commentLen;
    }
    return files;
  }

  function parseSharedStrings(xml) {
    const out = [];
    const items = xml.match(/<si\b[^>]*>[\s\S]*?<\/si>/g) || [];
    for (const item of items) {
      const texts = [...item.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((match) => xmlUnescape(match[1]));
      out.push(texts.join(""));
    }
    return out;
  }

  function parseSheetRows(xml, shared) {
    const rows = [];
    const chunks = xml.split(/<row\b/);
    for (let i = 1; i < chunks.length; i++) {
      const end = chunks[i].search(/<\/row>/);
      const body = end >= 0 ? chunks[i].slice(0, end) : chunks[i];
      const cells = [];
      const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
      let match;
      while ((match = cellRe.exec(body))) {
        const attrs = match[1];
        const inner = match[2] || "";
        const col = colIndex(xmlAttr(attrs, "r"));
        const type = xmlAttr(attrs, "t");
        let value = "";
        if (type === "inlineStr") {
          value = [...inner.matchAll(/<t\b[^>]*>([\s\S]*?)<\/t>/g)].map((item) => xmlUnescape(item[1])).join("");
        } else if (type === "s") {
          const index = Number((inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1] || 0);
          value = shared[index] || "";
        } else {
          const raw = inner.match(/<v>([\s\S]*?)<\/v>/);
          value = raw ? xmlUnescape(raw[1]) : "";
        }
        while (cells.length < col) cells.push("");
        cells[col] = value;
      }
      if (cells.some((cell) => String(cell).trim())) rows.push(cells);
    }
    return rows;
  }

  async function workbookFromXlsx(bytes) {
    const files = await unzip(bytes);
    const decoder = new TextDecoder();
    const text = (name) => (files[name] ? decoder.decode(files[name]) : "");
    const workbook = text("xl/workbook.xml");
    const rels = text("xl/_rels/workbook.xml.rels");
    if (!workbook) throw new Error("Today's workbook could not be read.");
    const shared = files["xl/sharedStrings.xml"] ? parseSharedStrings(text("xl/sharedStrings.xml")) : [];
    const targets = {};
    for (const rel of rels.match(/<Relationship\b[^>]*>/g) || []) {
      const id = xmlAttr(rel, "Id");
      let target = xmlAttr(rel, "Target");
      if (!id || !target) continue;
      if (target.startsWith("/")) target = target.slice(1);
      if (!target.startsWith("xl/")) target = `xl/${target.replace(/^\.?\//, "")}`;
      targets[id] = target;
    }
    const sheets = [];
    for (const tag of workbook.match(/<sheet\b[^>]*>/g) || []) {
      const name = normalizeLocation(xmlUnescape(xmlAttr(tag, "name"))) || "Sheet";
      const id = xmlAttr(tag, "r:id");
      const xml = text(targets[id] || "");
      sheets.push({ name, rows: xml ? parseSheetRows(xml, shared) : [] });
    }
    return { sheets };
  }

  function sheetRowCount(book) {
    return (book?.sheets || []).reduce((sum, sheet) => {
      if (sheet.name.toLowerCase() === TOTAL_SHEET.toLowerCase()) return sum;
      const header = sheet.rows[0]?.[0] === "Container ID" ? 1 : 0;
      return sum + Math.max(0, sheet.rows.length - header);
    }, 0);
  }

  function rebuildTotal(book) {
    const rows = [["Location", ...HEADERS]];
    for (const sheet of book.sheets) {
      if (sheet.name.toLowerCase() === TOTAL_SHEET.toLowerCase()) continue;
      const start = sheet.rows[0]?.[0] === "Container ID" ? 1 : 0;
      for (const row of sheet.rows.slice(start)) {
        if (!row.some((cell) => String(cell || "").trim())) continue;
        rows.push([sheet.name, ...row]);
      }
    }
    const rest = book.sheets.filter((sheet) => sheet.name.toLowerCase() !== TOTAL_SHEET.toLowerCase());
    book.sheets = [{ name: TOTAL_SHEET, rows }, ...rest];
  }

  function touchLocationClock() {
    lastScanAt = Date.now();
    try {
      GM_setValue(KEYS.locationIdle, lastScanAt);
    } catch {
      /* ignore */
    }
  }

  function ensureSheet(book, location) {
    const name = normalizeLocation(location) || "Location";
    let sheet = book.sheets.find((item) => item.name.toLowerCase() === name.toLowerCase());
    if (!sheet) {
      sheet = { name, rows: [HEADERS.slice()] };
      book.sheets.push(sheet);
    }
    if (!sheet.rows.length || sheet.rows[0][0] !== "Container ID") sheet.rows.unshift(HEADERS.slice());
    return sheet;
  }

  async function readSosFile(path) {
    const res = await gmReq(spFileUrl(path, "/$value"), {
      method: "GET",
      headers: { Accept: "text/plain" },
    });
    if (res.status === 404) return null;
    if (res.status < 200 || res.status >= 300) {
      lastError = `${res.status} ${clip(res.responseText, 180)}`;
      throw new Error(lastError);
    }
    return res.responseText || "";
  }

  async function readSosBytes(path) {
    const res = await gmReq(spFileUrl(path, "/$value"), {
      method: "GET",
      responseType: "arraybuffer",
      headers: { Accept: "application/octet-stream" },
    });
    if (res.status === 404) return null;
    if (res.status < 200 || res.status >= 300) {
      lastError = `${res.status} ${clip(res.responseText, 180)}`;
      throw new Error(lastError);
    }
    if (res.response instanceof ArrayBuffer) return new Uint8Array(res.response);
    const text = res.responseText || "";
    const bytes = new Uint8Array(text.length);
    for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i) & 0xff;
    return bytes.length ? bytes : null;
  }

  function excelFileIsOpen(status, text) {
    if (status === 423) return true;
    return status >= 400 && /locked|exclusive use|being edited|checked out|SPFileLock/i.test(String(text || ""));
  }

  function isAccessDenied(status, text) {
    const blob = `${status || ""} ${text || ""}`;
    return (
      Number(status) === 403 ||
      Number(status) === 401 ||
      /access denied|unauthorizedaccessexception|-2147024891|\b401\b/i.test(blob)
    );
  }

  function accessDeniedError(name) {
    const file = name || sosCache.name || "today's workbook";
    lastError = `Access denied. ${file} was not created.`;
    const err = new Error(lastError);
    err.code = "ACCESS_DENIED";
    err.fileName = file;
    return err;
  }

  function fileLockError(name) {
    const file = name || sosCache.name || "today's workbook";
    lastError = `Excel has ${file} open.`;
    const err = new Error(lastError);
    err.code = "FILE_LOCK";
    err.fileName = file;
    return err;
  }

  function matchTag(etag) {
    const s = String(etag || "").trim();
    if (!s || s === "*") return "*";
    return s.startsWith('"') ? s : `"${s}"`;
  }

  function writeFailure(name, status, text, quiet) {
    if (excelFileIsOpen(status, text)) {
      if (quiet) {
        const err = new Error(`Excel has ${name} open.`);
        err.code = "EOL_LOCK";
        return err;
      }
      return fileLockError(name);
    }
    if (isAccessDenied(status, text)) {
      if (quiet) {
        const err = new Error(`Access denied. ${name} was not updated.`);
        err.code = "EOL_PUBLISH";
        return err;
      }
      return accessDeniedError(name);
    }
    const message = `${status} ${clip(text, 180)}`;
    if (!quiet) lastError = message;
    const err = new Error(quiet ? message : lastError);
    if (status === 412) err.code = "CONFLICT";
    else if (quiet) err.code = "EOL_PUBLISH";
    return err;
  }

  async function writeSosFile(name, bytes, opts = {}) {
    const quiet = Boolean(opts.quiet);
    const d = await digest();
    const url = `${SP_SITE}/_api/web/GetFolderByServerRelativeUrl(@p)/Files/add(url='${name.replace(
      /'/g,
      ""
    )}',overwrite=true)?@p='${quotePath(SOS_FOLDER)}'`;
    const headers = {
        Accept: "application/json;odata=nometadata",
      "Content-Type": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        "X-RequestDigest": d,
    };
    if (opts.etag) headers["If-Match"] = matchTag(opts.etag);
    const body = bytesToBinaryString(bytes);
    const send = () => gmReq(url, { method: "POST", headers, body, binary: true });
    const res = await send();
    if (res.status < 200 || res.status >= 300) {
      if (!opts.etag && /404|DirectoryNotFound|File Not Found/i.test(`${res.status} ${res.responseText || ""}`)) {
        await assertSosFolder();
        const retry = await send();
        if (retry.status >= 200 && retry.status < 300) {
          if (!quiet) {
            lastError = "";
            fileOk = true;
          }
          return;
        }
        throw writeFailure(name, retry.status, retry.responseText, quiet);
      }
      throw writeFailure(name, res.status, res.responseText, quiet);
    }
    if (!quiet) {
      lastError = "";
      fileOk = true;
    }
  }

  function rowsFromResult(containerId, result, alias) {
    const inventory = result.inventory && result.inventory.length ? result.inventory : [{}];
    const extra = Math.max(0, inventory.length - 1);
    return inventory.map((inv, i) => {
      const status = result.ok ? "OK" : result.error === "NOT_FOUND" ? "NOT FOUND" : "ERROR";
      const notes = result.ok
        ? i === 0 && extra
          ? `${extra} more SKU(s) in extra rows`
          : ""
        : result.notes || result.error || "Lookup failed";
      return [
        result.containerId || containerId,
        nowIso(),
        i === 0 ? cellText(result.dropped) : "",
        alias,
        i === 0 ? result.containerType || "" : "",
        i === 0 ? result.totalUnits || "" : "",
        i === 0 ? result.oldestAge || "" : "",
        i === 0 ? result.parentContainer || "" : "",
        i === 0 ? result.parentType || "" : "",
        i === 0 ? result.grandparent || "" : "",
        inv.age || (i === 0 ? result.oldestAge || "" : ""),
        inv.fcSku || "",
        inv.quantity || "",
        inv.owner || "",
        inv.disposition || "",
        i === 0 ? status : "",
        i === 0 ? notes : "",
      ];
    });
  }

  let saveChain = Promise.resolve();
  function enqueueSave(fn) {
    const run = saveChain.then(fn, fn);
    saveChain = run.then(
      () => undefined,
      () => undefined
    );
    return run;
  }

  async function ensureSosCache(alias) {
    if (sosCache.book && sosCache.alias === alias && sosCache.day === fileDate()) return;
    await assertSosFolder();
    const name = fileNameFor(alias);
    let bytes = await readSosBytes(filePathFor(name));
    if (!bytes || !bytes.length) {
      try {
        bytes = await readSosBytes(`${OLD_SOS_FOLDER}/${name}`);
      } catch {
        bytes = null;
      }
    }
    let book = null;
    if (bytes && bytes.length) book = await workbookFromXlsx(bytes);
    if (!book) {
      book = { sheets: [] };
      const csv = await readSosFile(filePathFor(csvNameFor(alias)));
      if (csv) {
        const rows = parseCsv(csv);
        if (rows.length) {
          if (rows[0][0] !== "Container ID") rows.unshift(HEADERS.slice());
          book.sheets.push({ name: "Unassigned", rows });
        }
      }
    }
    sosCache.alias = alias;
    sosCache.day = fileDate();
    sosCache.name = name;
    sosCache.book = book;
    sosCache.records = recordsFromBook(book);
  }

  function locationSheetName(raw, used) {
    let base = normalizeLocation(raw) || "Unknown";
    if (base.toLowerCase() === "dashboard") base = "Dashboard location";
    base = base.slice(0, 31);
    let name = base;
    let n = 2;
    while (used.has(name.toLowerCase())) {
      const suffix = " " + n;
      name = base.slice(0, Math.max(1, 31 - suffix.length)) + suffix;
      n += 1;
    }
    used.add(name.toLowerCase());
    return name;
  }

  function locationSheetRows(records) {
    const rows = [["Location", "Parent", "Container", "Age", "Status", "Units", "Scanned At", "Dropped"]];
    for (const rec of records) {
      rows.push([rec.location, rec.parent, rec.container, rec.age, rec.status, rec.units, rec.scannedAt || "", rec.dropped || ""]);
    }
    return rows;
  }

  function dashboardBook(records) {
    const list = records || [];
    const sheets = [{ name: "Dashboard", rows: dashboardSheetRows(list) }];
    const groups = new Map();
    for (const rec of list) {
      const key = normalizeLocation(rec.location) || "Unknown";
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(rec);
    }
    const used = new Set(["dashboard"]);
    const names = Array.from(groups.keys()).sort((a, b) => a.localeCompare(b, undefined, { sensitivity: "base" }));
    for (const name of names) {
      sheets.push({ name: locationSheetName(name, used), rows: locationSheetRows(groups.get(name)) });
    }
    return { sheets };
  }

  function isEolLocation(location) {
    const name = normalizeLocation(location).toLowerCase();
    return EOL_LOCATIONS.some((item) => item.toLowerCase() === name);
  }

  function scanClock(scannedAt) {
    const match = cellText(scannedAt).match(/^(\d{4}-\d{2}-\d{2})[ T](\d{2}):(\d{2})/);
    if (!match) return null;
    return { date: match[1], minutes: Number(match[2]) * 60 + Number(match[3]) };
  }

  function previousDate(iso) {
    const [year, month, day] = iso.split("-").map(Number);
    const date = new Date(year, month - 1, day);
    date.setDate(date.getDate() - 1);
    const p = (n) => String(n).padStart(2, "0");
    return `${date.getFullYear()}-${p(date.getMonth() + 1)}-${p(date.getDate())}`;
  }

  function shiftKey(scannedAt) {
    const clock = scanClock(scannedAt);
    if (!clock) return null;
    if (clock.minutes >= 6 * 60 && clock.minutes <= 17 * 60 + 59) return { shift: "Day", date: clock.date };
    if (clock.minutes >= 18 * 60) return { shift: "Night", date: clock.date };
    return { shift: "Night", date: previousDate(clock.date) };
  }

  function shiftOffset(scannedAt, shift) {
    const clock = scanClock(scannedAt);
    if (!clock) return null;
    const start = shift === "Night" ? 18 * 60 : 6 * 60;
    let offset = clock.minutes - start;
    if (offset < 0) offset += 24 * 60;
    if (offset < 0 || offset >= EOL_SHIFT_MINUTES) return null;
    return offset;
  }

  function shiftClockLabel(offset, shift) {
    const start = shift === "Night" ? 18 * 60 : 6 * 60;
    const minutes = (start + offset) % (24 * 60);
    let hour = Math.floor(minutes / 60);
    const minute = String(minutes % 60).padStart(2, "0");
    const suffix = hour >= 12 ? "PM" : "AM";
    hour %= 12;
    if (hour === 0) hour = 12;
    return `${hour}:${minute} ${suffix}`;
  }

  function shiftRangeLabel(start, end, shift) {
    return `${shiftClockLabel(start, shift)}–${shiftClockLabel(end, shift)}`;
  }

  const EOL_WINDOW_GROUPS = [
    [{ name: "all", start: 0, end: 719 }],
    [
      { name: "1st Half", start: 0, end: 389 },
      { name: "2nd Half", start: 390, end: 719 },
    ],
    [
      { name: "1st Quarter", start: 0, end: 180 },
      { name: "2nd Quarter", start: 181, end: 389 },
      { name: "3rd Quarter", start: 390, end: 510 },
      { name: "4th Quarter", start: 511, end: 719 },
    ],
    [
      { start: 0, end: 120 },
      { start: 121, end: 180 },
      { start: 181, end: 240 },
      { start: 241, end: 300 },
      { start: 301, end: 360 },
      { start: 361, end: 420 },
      { start: 421, end: 480 },
      { start: 481, end: 540 },
      { start: 541, end: 600 },
      { start: 601, end: 660 },
      { start: 661, end: 719 },
    ],
  ];

  function eolFileName(date, shift) {
    return `LineFlush_EOL_${date}_${shift}.xlsx`;
  }

  function percentShares(counts) {
    const total = counts.reduce((sum, count) => sum + count, 0);
    if (!total) return counts.map(() => 0);
    const exact = counts.map((count) => (count * 100) / total);
    const base = exact.map((value) => Math.floor(value));
    let left = 100 - base.reduce((sum, value) => sum + value, 0);
    const order = exact
      .map((value, index) => ({ index, frac: value - base[index] }))
      .sort((a, b) => b.frac - a.frac || a.index - b.index);
    for (let i = 0; i < left; i++) base[order[i].index] += 1;
    return base;
  }

  function eolRank(name) {
    const idx = EOL_LOCATIONS.findIndex((item) => item.toLowerCase() === String(name || "").toLowerCase());
    return idx < 0 ? EOL_LOCATIONS.length : idx;
  }

  function summarizeEolBlock(records) {
    const groups = new Map();
    for (const rec of records) {
      const eol = normalizeLocation(rec.location) || "Unknown";
      const drop = cellText(rec.parent) || "(no parent)";
      if (!groups.has(eol)) groups.set(eol, new Map());
      const drops = groups.get(eol);
      if (!drops.has(drop)) drops.set(drop, { containers: 0, units: 0 });
      const group = drops.get(drop);
      group.containers += 1;
      group.units += unitCount(rec.units);
    }
    const eols = [...groups.keys()].sort(
      (a, b) => eolRank(a) - eolRank(b) || a.localeCompare(b, undefined, { sensitivity: "base" })
    );
    const lines = [];
    for (const eol of eols) {
      const drops = groups.get(eol);
      const names = [...drops.keys()].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: "base" }));
      const counts = names.map((name) => drops.get(name).containers);
      const pcts = percentShares(counts);
      names.forEach((name, index) => {
        const group = drops.get(name);
        lines.push([eol, name, formatUnits(group.containers), formatUnits(group.units), `${pcts[index]}%`]);
      });
    }
    return lines;
  }

  function eolWindowTitle(window, shift) {
    const range = shiftRangeLabel(window.start, window.end, shift);
    if (window.name === "all") return `${shift === "Night" ? "All Night" : "All Day"}  ·  ${range}`;
    if (window.name) return `${window.name}  ·  ${range}`;
    return range;
  }

  function eolWindowBlock(title, records) {
    const rows = [[title, "", "", "", ""], ["EOL", "Dropzone", "Containers", "Units", "Percent"]];
    const kinds = [
      ["title", "title", "title", "title", "title"],
      ["header", "header", "header", "header", "header"],
    ];
    const lines = summarizeEolBlock(records);
    if (!lines.length) {
      rows.push(["No scans", "", "", "", ""]);
      kinds.push(["band0", "band0", "band0", "band0", "band0"]);
      return { rows, kinds };
    }
    let prev = "";
    let band = 0;
    for (const line of lines) {
      if (prev && line[0] !== prev) {
        rows.push(["", "", "", "", ""]);
        kinds.push(["", "", "", "", ""]);
        band = band ? 0 : 1;
      }
      prev = line[0];
      const kind = band ? "band1" : "band0";
      rows.push(line);
      kinds.push([kind, kind, kind, kind, kind]);
    }
    return { rows, kinds };
  }

  function eolSummarySheet(records, shift) {
    const mode = shift === "Night" ? "Night" : "Day";
    const rows = [];
    const kinds = [];
    const merges = [];
    const ensure = (row, col) => {
      while (rows.length <= row) {
        rows.push([]);
        kinds.push([]);
      }
      while (rows[row].length <= col) {
        rows[row].push("");
        kinds[row].push("");
      }
    };
    let col = 0;
    for (const group of EOL_WINDOW_GROUPS) {
      let row = 0;
      for (const window of group) {
        const matched = (records || []).filter((rec) => {
          const offset = shiftOffset(rec.scannedAt, mode);
          return offset != null && offset >= window.start && offset <= window.end;
        });
        const block = eolWindowBlock(eolWindowTitle(window, mode), matched);
        merges.push(`${colLetters(col)}${row + 1}:${colLetters(col + 4)}${row + 1}`);
        for (let r = 0; r < block.rows.length; r++) {
          for (let c = 0; c < 5; c++) {
            ensure(row + r, col + c);
            rows[row + r][col + c] = block.rows[r][c];
            kinds[row + r][col + c] = block.kinds[r][c];
          }
        }
        row += block.rows.length + 1;
      }
      col += 6;
    }
    const widths = [];
    for (let group = 0; group < EOL_WINDOW_GROUPS.length; group++) {
      widths.push(22, 28, 14, 12, 12, 3);
    }
    return { name: "Summary", rows, kinds, merges, widths };
  }

  function eolPersonName(alias, used) {
    let base = normalizeLocation(alias) || "operator";
    if (base.toLowerCase() === "summary") base = "operator";
    return locationSheetName(base, used);
  }

  function eolShiftRecords(records, shift, shiftDate) {
    return (records || []).filter((rec) => {
      if (!isEolLocation(rec.location)) return false;
      const key = shiftKey(rec.scannedAt);
      return Boolean(key && key.shift === shift && (!shiftDate || key.date === shiftDate));
    });
  }

  function mergeShiftRecords(existing, personalRecords, personalDate, shift, shiftDate) {
    const mine = eolShiftRecords(personalRecords, shift, shiftDate);
    const seen = new Set(mine.map((rec) => [rec.container, rec.scannedAt, rec.location].join("\u0001")));
    const kept = (existing || []).filter((rec) => {
      const key = shiftKey(rec.scannedAt);
      const clock = scanClock(rec.scannedAt);
      if (!key || key.shift !== shift || key.date !== shiftDate || !clock || clock.date === personalDate) return false;
      return !seen.has([rec.container, rec.scannedAt, rec.location].join("\u0001"));
    });
    return [...kept, ...mine];
  }

  function eolWorkbook(people, shift) {
    const mode = shift === "Night" ? "Night" : "Day";
    const used = new Set(["summary"]);
    const sorted = [...(people || [])].sort((a, b) =>
      String(a.alias || "").localeCompare(String(b.alias || ""), undefined, { sensitivity: "base" })
    );
    const personSheets = [];
    const all = [];
    for (const person of sorted) {
      const records = eolShiftRecords(person.records, mode);
      if (!records.length) continue;
      all.push(...records);
      personSheets.push({ name: eolPersonName(person.alias, used), rows: locationSheetRows(records) });
    }
    return { sheets: [eolSummarySheet(all, mode), ...personSheets] };
  }

  function peopleFromEolBook(book) {
    const people = [];
    for (const sheet of book?.sheets || []) {
      if (String(sheet.name || "").toLowerCase() === "summary") continue;
      const records = recordsFromDetailSheet(sheet);
      if (!records) continue;
      people.push({ alias: sheet.name, records });
    }
    return people;
  }

  function eolSheetMatches(people, alias, records) {
    const mine = (records || []).filter((rec) => isEolLocation(rec.location));
    const sheet = (people || []).find((person) => String(person.alias || "").toLowerCase() === String(alias || "").toLowerCase());
    if (!sheet) return mine.length === 0;
    if (sheet.records.length !== mine.length) return false;
    const key = (rec) => [rec.location, rec.parent, rec.container, rec.scannedAt].join("\u0001");
    const got = sheet.records.map(key).sort();
    const want = mine.map(key).sort();
    return got.every((item, index) => item === want[index]);
  }

  async function fileEtag(path) {
    const res = await gmReq(
      `${SP_SITE}/_api/web/GetFileByServerRelativeUrl(@p)?$select=ETag&@p='${quotePath(path)}'`,
      { headers: { Accept: "application/json;odata=nometadata" } }
    );
    if (res.status === 404) return null;
    if (res.status < 200 || res.status >= 300) {
      const err = new Error(`${res.status} ${clip(res.responseText, 180)}`);
      err.code = "EOL_PUBLISH";
      throw err;
    }
    let json = {};
    try {
      json = JSON.parse(res.responseText || "{}");
    } catch {
      json = {};
    }
    return json.ETag || json.d?.ETag || "*";
  }

  async function publishEolWorkbook(alias, records, scannedAt) {
    const key = shiftKey(scannedAt);
    if (!key) return "";
    const personalDate = dayStamp();
    const name = eolFileName(key.date, key.shift);
    const path = filePathFor(name);
    let lastErr = null;
    for (let attempt = 0; attempt < 6; attempt++) {
      if (attempt) await sleep(120 * attempt);
      let etag = null;
      let people = [];
      try {
        etag = await fileEtag(path);
        if (etag) {
          const bytes = await readSosBytes(path);
          if (bytes && bytes.length) people = peopleFromEolBook(await workbookFromXlsx(bytes));
        }
      } catch (err) {
        if (err?.code === "EOL_LOCK") throw err;
        if (!/404/.test(String(err?.message || err))) throw err;
      }
      const prior = people.find((person) => String(person.alias || "").toLowerCase() === String(alias || "").toLowerCase());
      const combined = mergeShiftRecords(prior?.records, records, personalDate, key.shift, key.date);
      const merged = people.filter((person) => String(person.alias || "").toLowerCase() !== String(alias || "").toLowerCase());
      merged.push({ alias, records: combined });
      try {
        await writeSosFile(name, await workbookBytes(eolWorkbook(merged, key.shift)), { etag: etag || "", quiet: true });
      } catch (err) {
        lastErr = err;
        if (err?.code === "CONFLICT") continue;
        throw err;
      }
      try {
        const checkBytes = await readSosBytes(path);
        const check = checkBytes && checkBytes.length ? peopleFromEolBook(await workbookFromXlsx(checkBytes)) : [];
        if (eolSheetMatches(check, alias, combined)) return name;
      } catch (err) {
        lastErr = err;
      }
    }
    const err = lastErr || new Error("EOL workbook was updated by someone else.");
    if (!err.code) err.code = "EOL_PUBLISH";
    throw err;
  }

  async function appendSosRows(record, alias, location) {
    await ensureSosCache(alias);
    const snapshot = sosCache.records.map((rec) => ({ ...rec }));
    const previous = sosCache.book;
    const history = recent.slice().reverse().map(historyRecord);
    sosCache.records = fileRecordsWithScanTimes(sosCache.records, history, record);
    sosCache.records.push(record);
    sosCache.book = dashboardBook(sosCache.records);
    try {
      await writeSosFile(sosCache.name, await workbookBytes(sosCache.book));
    } catch (err) {
      sosCache.records = snapshot;
      sosCache.book = previous;
      fileOk = false;
      err.record = record;
      err.rows = [[record.container]];
      err.alias = alias;
      err.location = location || record.location;
      if (!err.fileName) err.fileName = sosCache.name;
      throw err;
    }
    let eolNote = "";
    if (isEolLocation(record.location)) {
      try {
        await publishEolWorkbook(alias, sosCache.records, record.scannedAt);
      } catch (err) {
        eolNote =
          err?.code === "EOL_LOCK"
            ? "Your file saved. The EOL workbook is open in Excel."
            : "Your file saved. The EOL workbook did not update.";
      }
    }
    const session = {
      alias,
      day: fileDate(),
      name: sosCache.name,
      count: sosCache.records.length,
      location: record.location,
      eolNote,
      t: Date.now(),
    };
    GM_setValue(KEYS.session, session);
    return session;
  }

  const STATIONS_OUTER = "rccretstations";
  const STATIONS_DROPZONE = "dz-P-CR-EOL";

  function backgroundDropzone(enabled, dropzone, container) {
    const zone = cellText(dropzone);
    const id = cellText(container);
    if (!enabled || !zone || !id) return null;
    return { container: id, dropzone: zone };
  }

  function priorOuterLabel(live, prior) {
    const next = stripBracketText(live);
    const old = stripBracketText(prior);
    if (old && next.toLowerCase() === STATIONS_DROPZONE.toLowerCase()) return old;
    return next;
  }

  function rememberPriorOuter(container, outer) {
    const day = fileDate();
    const pack = GM_getValue("plf.preDropOuter", null);
    const map = pack && pack.day === day && pack.map && typeof pack.map === "object" ? { ...pack.map } : {};
    const old = stripBracketText(outer);
    if (!old) return;
    map[cellText(container).toLowerCase()] = old;
    GM_setValue("plf.preDropOuter", { day, map });
  }

  function rememberedPrior(container) {
    const pack = GM_getValue("plf.preDropOuter", null);
    if (!pack || pack.day !== fileDate() || !pack.map) return "";
    return cellText(pack.map[cellText(container).toLowerCase()]);
  }

  function reportedParent(parent, prior) {
    const full = cellText(parent) || "(no parent)";
    const kept = priorOuterLabel(full, prior);
    if (kept && kept.toLowerCase() !== stripBracketText(full).toLowerCase()) return kept;
    return full;
  }

  async function markContainerDropped(containerId) {
    const id = cellText(containerId).toLowerCase();
    if (!id || !sosCache.alias) return;
    await ensureSosCache(sosCache.alias);
    const records = sosCache.records || [];
    let index = -1;
    for (let i = records.length - 1; i >= 0; i--) {
      if (cellText(records[i].container).toLowerCase() === id) {
        index = i;
        break;
      }
    }
    if (index < 0 || records[index].dropped === "Dropped") return;
    const snapshot = records.map((rec) => ({ ...rec }));
    const previous = sosCache.book;
    const next = records.map((rec, i) => (i === index ? { ...rec, dropped: "Dropped" } : rec));
    sosCache.records = next;
    sosCache.book = dashboardBook(next);
    try {
      await writeSosFile(sosCache.name, await workbookBytes(sosCache.book));
    } catch (err) {
      sosCache.records = snapshot;
      sosCache.book = previous;
      throw err;
    }
  }

  function stationsDropPrompt(enabled, outerLocation, container) {
    if (enabled !== true) return null;
    const outer = stripBracketText(outerLocation).toLowerCase();
    const id = cellText(container);
    if (!id || outer !== STATIONS_OUTER) return null;
    return { container: id, dropzone: STATIONS_DROPZONE };
  }

  function dropAskBlocked(containerId, state) {
    const id = cellText(containerId).toLowerCase();
    if (!id) return true;
    const holdId = cellText(state?.holdContainer).toLowerCase();
    const currentId = cellText(state?.currentContainer).toLowerCase();
    const phase = cellText(state?.phase);
    const waiting = state?.waiting === true;
    const inFlight = waiting && holdId === id && phase !== "failed";
    const showingAsk = !waiting && currentId === id;
    return inFlight || showingAsk;
  }

  function normalizeSavedDropzones(list) {
    const source = Array.isArray(list) ? list : [STATIONS_DROPZONE];
    const seen = new Set();
    const out = [];
    for (const item of source) {
      const name = cellText(item).slice(0, 40);
      const key = name.toLowerCase();
      if (!name || seen.has(key)) continue;
      seen.add(key);
      out.push(name);
    }
    return out;
  }

  function loadSavedDropzones() {
    return normalizeSavedDropzones(GM_getValue(KEYS.dropzones, null));
  }

  function saveSavedDropzones(list) {
    const next = normalizeSavedDropzones(list);
    GM_setValue(KEYS.dropzones, next);
    return next;
  }

  function dropzoneDebugView(state) {
    const saved = Array.isArray(state?.saved) ? state.saved.map((item) => cellText(item)).filter(Boolean) : [];
    const events = Array.isArray(state?.trace?.events) ? state.trace.events.slice(-12) : [];
    const jobs = Array.isArray(state?.queue?.jobs) ? state.queue.jobs : [];
    const cursor = Number(state?.cursor) || 0;
    const pending = jobs
      .filter((job) => job && Number(job.n) > cursor)
      .map((job) => ({ n: Number(job.n), container: cellText(job.container), dropzone: cellText(job.dropzone) }));
    const rawStatus = state?.status && typeof state.status === "object" ? state.status : null;
    const heartbeat = Number(state?.heartbeat) || 0;
    const now = Number(state?.now) || 0;
    return {
      ask: state?.ask === true,
      saved,
      events,
      pending,
      status: rawStatus
        ? {
            container: cellText(rawStatus.container),
            dropzone: cellText(rawStatus.dropzone),
            ok: Boolean(rawStatus.ok),
            error: cellText(rawStatus.error),
            detail: cellText(rawStatus.detail),
            t: Number(rawStatus.t) || 0,
          }
        : null,
      tried: cellText(state?.tried?.href) || cellText(state?.target),
      landed: cellText(state?.landed?.href),
      landedTitle: cellText(state?.landed?.title),
      landedAgeMs: state?.landed?.t ? Math.max(0, now - (Number(state.landed.t) || 0)) : null,
      heartbeatAgeMs: heartbeat ? Math.max(0, now - heartbeat) : null,
      moveOpen: Boolean(heartbeat && now - heartbeat < HEARTBEAT_STALE_MS),
    };
  }

  function rememberDropzone(event) {
    const prev = GM_getValue(KEYS.dropzoneTrace, null);
    const events = Array.isArray(prev?.events) ? prev.events : [];
    const next = [...events, { t: nowIso(), ...event }].slice(-12);
    const trace = { events: next };
    GM_setValue(KEYS.dropzoneTrace, trace);
    return trace;
  }

  function scanBurstKeys(text) {
    return [...Array.from(cellText(text)), "Enter"];
  }

  function moveStableText(text) {
    return String(text || "")
      .replace(/\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AP]M)?/gi, "#")
      .replace(/\s+/g, " ")
      .trim();
  }

  function moveBadPhrase(before, after) {
    const re = /\b(invalid|not found|unknown barcode|unknown|error|failed|cannot|can't|does not|doesn't|unrecognized|no such|try again)\b/gi;
    const phrases = (text) => new Set((String(text).match(re) || []).map((item) => item.toLowerCase()));
    const prev = phrases(before);
    for (const phrase of phrases(after)) {
      if (!prev.has(phrase)) return phrase;
    }
    return "";
  }

  function moveTokenCount(text, token) {
    const needle = cellText(token).toLowerCase();
    if (!needle) return 0;
    const hay = moveStableText(text).toLowerCase();
    let count = 0;
    let from = 0;
    while (from < hay.length) {
      const at = hay.indexOf(needle, from);
      if (at < 0) break;
      count += 1;
      from = at + needle.length;
    }
    return count;
  }

  function moveScreenProblem(text) {
    const screen = String(text || "");
    if (/not of appropriate type/i.test(screen)) return "Not the right type";
    if (/scan was unsuccessful/i.test(screen)) return "Scan was unsuccessful";
    return "";
  }

  function moveScanAccepted(before, after, token) {
    const problem = moveScreenProblem(after);
    if (problem) return { ok: false, error: problem };
    const bad = moveBadPhrase(before, after);
    if (bad) return { ok: false, error: bad };
    if (!cellText(token) || moveTokenCount(after, token) <= moveTokenCount(before, token)) {
      return { ok: false, error: "Page did not show " + cellText(token) };
    }
    return { ok: true, error: "" };
  }

  function containerJustMoved(before, after, container) {
    const id = cellText(container).toLowerCase();
    if (!id) return false;
    const moved = (text) => {
      const hay = moveStableText(text).toLowerCase();
      let from = 0;
      while (from < hay.length) {
        const at = hay.indexOf(id, from);
        if (at < 0) return false;
        if (/^\s*moved/.test(hay.slice(at + id.length, at + id.length + 12))) return true;
        from = at + id.length;
      }
      return false;
    };
    return /move successful/i.test(after) && moved(after) && !moved(before);
  }

  function moveTabStillOpen(heartbeat, hidden, now, staleMs) {
    const beat = Number(heartbeat) || 0;
    const closed = Number(hidden) || 0;
    const clock = Number(now) || 0;
    const stale = Number(staleMs) || 0;
    if (!beat || !clock || clock - beat >= stale) return false;
    if (closed >= beat) return false;
    return true;
  }

  function moveCheckDue(at, now) {
    const stamp = Number(at) || 0;
    const clock = Number(now) || 0;
    if (!stamp || !clock) return true;
    return clock - stamp >= MOVE_CHECK_MS;
  }

  function halfHourSlot(now) {
    const clock = new Date(Number(now) || 0);
    if (Number.isNaN(clock.getTime())) return "";
    const pad = (n) => String(n).padStart(2, "0");
    const minutes = clock.getMinutes() < 30 ? "00" : "30";
    return `${clock.getFullYear()}-${pad(clock.getMonth() + 1)}-${pad(clock.getDate())}T${pad(clock.getHours())}:${minutes}`;
  }

  function moveCheckDone(record, now) {
    const slot = halfHourSlot(now);
    if (!slot || !record || typeof record !== "object") return false;
    return Number(record[slot]) > 0;
  }

  function markMoveCheck(record, slot, now) {
    const key = cellText(slot);
    const book = record && typeof record === "object" ? record : {};
    const next = {};
    const day = key.slice(0, 10);
    Object.keys(book).forEach((name) => {
      if (day && String(name).startsWith(day) && Number(book[name]) > 0) next[name] = Number(book[name]);
    });
    if (key) next[key] = Number(now) || Date.now();
    return next;
  }

  function moveBatchBadPhrase(before, after) {
    const needles = [
      "invalid",
      "not found",
      "unknown barcode",
      "unsuccessful",
      "not be moved",
      "can not",
      "cannot",
      "can't",
      "does not",
      "doesn't",
      "unrecognized",
      "no such",
      "already scanned",
      "try a different",
      "try again",
      "failed",
      "error",
      "unknown",
    ];
    const prev = String(before || "").toLowerCase();
    const next = String(after || "").toLowerCase();
    for (const phrase of needles) {
      if (next.includes(phrase) && !prev.includes(phrase)) return phrase;
    }
    return "";
  }

  function moveBatchContainerAccepted(before, after) {
    const problem = moveScreenProblem(after);
    if (problem) return { ok: false, error: problem };
    const bad = moveBatchBadPhrase(before, after);
    if (bad) return { ok: false, error: bad };
    if (moveStableText(after) === moveStableText(before)) return { ok: false, error: "Page did not change" };
    return { ok: true, error: "" };
  }

  function moveDropAccepted(before, after, _token, _container) {
    if (/fcmenu/i.test(String(after || ""))) return { ok: false, error: "FC Menu opened" };
    const problem = moveScreenProblem(after);
    if (problem) return { ok: false, error: problem };
    const bad = moveBatchBadPhrase(before, after);
    if (bad) return { ok: false, error: bad };
    if (moveStableText(after) === moveStableText(before)) return { ok: false, error: "Page did not change" };
    if (!/move successful/i.test(after) || /move successful/i.test(before)) {
      return { ok: false, error: "Page did not say Move Successful" };
    }
    return { ok: true, error: "" };
  }

  function moveTabShouldClose(state) {
    if (state?.success !== true || state?.armed !== true) return false;
    if (state?.scriptOwned !== true) return false;
    if (state?.working === true) return false;
    if (state?.pending === true) return false;
    return true;
  }

  function moveIsScanPage(href, title) {
    if (/404|not found/i.test(cellText(title))) return false;
    try {
      const parsed = new URL(cellText(href));
      return /aft-moveapp/i.test(parsed.hostname)
        && /\/move-container(?:\/|$)/i.test(parsed.pathname)
        && Boolean(parsed.searchParams.get("jobId"));
    } catch {
      return false;
    }
  }

  function movePageReady(href, title, text, readyState) {
    if (!moveIsScanPage(href, title)) return false;
    const screen = String(text || "");
    if (/scan was unsuccessful|not of appropriate type|scan a pallet/i.test(screen)) return false;
    if (/scan destination/i.test(screen) && !/scan source|scan container/i.test(screen)) return false;
    if (!/scan source|scan container|waiting for scan/i.test(screen)) return false;
    if (readyState && readyState !== "complete" && readyState !== "interactive") return false;
    return true;
  }

  function moveStatusNoise(text) {
    const name = cellText(text).toLowerCase();
    return name.startsWith("dropzone waiting")
      || name.startsWith("move app is open")
      || name.startsWith("ready to scan")
      || name.startsWith("opening ")
      || name.startsWith("sending ")
      || name.startsWith("container scan")
      || name.startsWith("waiting for a container")
      || name.startsWith("this page cannot")
      || name.startsWith("the page is showing")
      || name.startsWith("source accepted")
      || name.startsWith("source stopped")
      || name.startsWith("destination accepted")
      || name.startsWith("destination stopped")
      || name.startsWith("stopped.");
  }

  function moveWorkflowScore(text) {
    const name = cellText(text).toLowerCase();
    if (!name || /pallet/.test(name) || moveStatusNoise(name)) return -1;
    let score = 0;
    if (/drop\s*zone/.test(name)) score += 5;
    if (/container/.test(name)) score += 3;
    if (/tote/.test(name)) score += 3;
    return score;
  }

  function moveChromeLabel(text) {
    const name = cellText(text).toLowerCase();
    if (!name || moveStatusNoise(name)) return true;
    return /^(menu|sign out|reset session|continue|confirm|confirm move|select workflow|source)$/.test(name)
      || /scan source|scan destination|scan a pallet|not of appropriate type|waiting for scan/.test(name);
  }

  function moveWorkflowPick(labels) {
    const texts = (Array.isArray(labels) ? labels : []).map((item) => cellText(item)).filter(Boolean);
    const ranked = texts
      .map((text) => ({ text, score: moveWorkflowScore(text) }))
      .filter((item) => item.score > 0)
      .sort((a, b) => b.score - a.score || a.text.localeCompare(b.text));
    if (ranked.length) return ranked[0].text;
    const neutral = texts.filter((text) => !moveChromeLabel(text) && moveWorkflowScore(text) === 0 && text.length <= 40);
    return neutral.length === 1 ? neutral[0] : "";
  }

  function noteMoveLanded() {
    GM_setValue(KEYS.dropzoneLanded, {
      href: location.href,
      title: document.title || "",
      t: Date.now(),
    });
  }

  function moveFresh() {
    if (isMoveApp && isTop && moveIsScanPage(location.href, document.title)) return true;
    const landed = GM_getValue(KEYS.dropzoneLanded, null);
    if (landed && !moveIsScanPage(landed.href, landed.title)) return false;
    const t = Number(GM_getValue(KEYS.dropzoneHeartbeat, 0)) || 0;
    return Date.now() - t < HEARTBEAT_STALE_MS;
  }

  function enqueueBackgroundDropzone(container, dropzone) {
    const job = backgroundDropzone(true, dropzone, container);
    if (!job) return null;
    const pack = GM_getValue(KEYS.dropzoneQueue, { n: 0, jobs: [] }) || { n: 0, jobs: [] };
    const cursor = Number(GM_getValue(KEYS.dropzoneCursor, 0)) || 0;
    const id = job.container.toLowerCase();
    const pending = (Array.isArray(pack.jobs) ? pack.jobs : []).some((item) => (
      item && Number(item.n) > cursor && cellText(item.container).toLowerCase() === id
    ));
    if (pending) return null;
    const n = Number(pack.n || 0) + 1;
    const jobs = [...(Array.isArray(pack.jobs) ? pack.jobs : []), { n, container: job.container, dropzone: job.dropzone, t: Date.now() }];
    GM_setValue(KEYS.dropzoneQueue, { n, jobs: jobs.slice(-30) });
    return job;
  }

  function forgetQueuedContainer(container) {
    const id = cellText(container).toLowerCase();
    if (!id) return;
    const pack = GM_getValue(KEYS.dropzoneQueue, null);
    if (!pack) return;
    const jobs = (Array.isArray(pack.jobs) ? pack.jobs : []).filter((job) => cellText(job?.container).toLowerCase() !== id);
    GM_setValue(KEYS.dropzoneQueue, { ...pack, jobs });
  }

  function noteMoveCheckAttempt() {
    const slot = cellText(GM_getValue("plf.checkSlot", ""));
    if (!slot) return;
    const now = Date.now();
    GM_setValue(KEYS.moveChecks, markMoveCheck(GM_getValue(KEYS.moveChecks, null), slot, now));
    GM_setValue("plf.checkSlot", "");
    rememberDropzone({ step: "check-slot", dropzone: slot });
  }

  let moveTabOpenedAt = 0;
  function ensureMoveTab() {
    const now = Date.now();
    const checking = !moveCheckDone(GM_getValue(KEYS.moveChecks, null), now);
    const href = checking ? LOGIN_URL : MOVE_URL;
    const heartbeat = Number(GM_getValue(KEYS.dropzoneHeartbeat, 0)) || 0;
    const hidden = Number(GM_getValue("plf.moveTabHidden", 0)) || 0;
    if (moveTabStillOpen(heartbeat, hidden, Date.now(), HEARTBEAT_STALE_MS)) return;
    if (Date.now() - moveTabOpenedAt < 4000) return;
    moveTabOpenedAt = Date.now();
    if (checking) {
      GM_setValue("plf.menuDrive", now);
      GM_setValue("plf.menu147Done", 0);
      GM_setValue("plf.menuReached", 0);
      GM_setValue("plf.menuHostAt", 0);
      GM_setValue("plf.itServiceAt", 0);
      GM_setValue("plf.checkSlot", halfHourSlot(now));
    } else {
      GM_setValue("plf.menuDrive", 0);
    }
    GM_setValue("plf.scriptMoveOpen", { t: Date.now() });
    GM_setValue(KEYS.dropzoneTried, { href, t: Date.now() });
    GM_setValue(KEYS.dropzoneNudge, Date.now());
    rememberDropzone({ step: "opening", dropzone: href });
    GM_setValue("plf.dropzoneClaim", { n: 0, t: 0, tab: "" });
    try {
      GM_openInTab(href, { active: true, insert: true, setParent: true });
    } catch {
      /* The drop tab could not be opened. */
    }
  }

  function onJob200() {
    try {
      const parsed = new URL(location.href);
      return /aft-moveapp/i.test(parsed.hostname)
        && /\/move-container(?:\/|$)/i.test(parsed.pathname)
        && parsed.searchParams.get("jobId") === "200";
    } catch {
      return false;
    }
  }

  function onMoveMenu() {
    try {
      const parsed = new URL(location.href);
      return /aft-moveapp/i.test(parsed.hostname)
        && /\/move-container\/?$/i.test(parsed.pathname)
        && !parsed.searchParams.get("jobId");
    } catch {
      return false;
    }
  }

  function clickIndividualMove() {
    const text = document.getElementById("menu-entry-text-2");
    const row = document.getElementById("menu-entry-move-2");
    const el = row || text;
    if (!el) {
      if (!moveClickButton("Move containers individually")) return false;
      rememberDropzone({ step: "individual", dropzone: "Move containers individually" });
      return true;
    }
    movePress(el);
    if (text && text !== el) movePress(text);
    rememberDropzone({ step: "individual", dropzone: "Move containers individually" });
    return true;
  }

  function moveEachRoot(visit) {
    const seen = new Set();
    const walk = (root) => {
      if (!root || seen.has(root) || !root.querySelectorAll) return;
      seen.add(root);
      visit(root);
      root.querySelectorAll("*").forEach((el) => {
        if (el.shadowRoot) walk(el.shadowRoot);
      });
      root.querySelectorAll("iframe, frame").forEach((frame) => {
        try {
          if (frame.contentDocument) walk(frame.contentDocument);
        } catch {
          /* A cross-origin frame stays on its own page. */
        }
      });
    };
    walk(document);
  }

  function moveScreenText() {
    let out = "";
    const walk = (node) => {
      if (!node || out.length > 50000) return;
      if (node.nodeType === 3) {
        out += node.nodeValue;
        return;
      }
      if (node.nodeType !== 1 && node.nodeType !== 11) return;
      if (node.nodeType === 1) {
        const tag = node.tagName;
        if (tag === "SCRIPT" || tag === "STYLE" || tag === "NOSCRIPT") return;
        if (node.id && String(node.id).startsWith("plf-")) return;
        const view = node.ownerDocument?.defaultView;
        if (view) {
          const style = view.getComputedStyle(node);
          if (style.display === "none" || style.visibility === "hidden") return;
        }
        if (node.shadowRoot) walk(node.shadowRoot);
      }
      const kids = node.childNodes || [];
      for (let i = 0; i < kids.length; i += 1) walk(kids[i]);
    };
    if (document.body) walk(document.body);
    document.querySelectorAll("iframe, frame").forEach((frame) => {
      try {
        if (frame.contentDocument?.body) walk(frame.contentDocument.body);
      } catch {
        /* A cross-origin frame stays on its own page. */
      }
    });
    return out.replace(/\s+/g, " ").trim().slice(0, 50000);
  }

  function moveDeepActive(doc) {
    let el = doc?.activeElement || null;
    const guard = new Set();
    while (el?.shadowRoot?.activeElement && !guard.has(el)) {
      guard.add(el);
      el = el.shadowRoot.activeElement;
    }
    return el;
  }

  function moveVisible(el) {
    if (!el || el.nodeType !== 1 || !el.getBoundingClientRect) return false;
    const view = el.ownerDocument?.defaultView;
    if (!view) return false;
    const style = view.getComputedStyle(el);
    if (style.display === "none" || style.visibility === "hidden") return false;
    const rect = el.getBoundingClientRect();
    return rect.width > 0 && rect.height > 0;
  }

  function moveTextField(el) {
    if (!el || el.nodeType !== 1) return false;
    if (el.isContentEditable) return true;
    const tag = el.tagName;
    if (tag === "TEXTAREA") return true;
    if (tag !== "INPUT") return false;
    const type = String(el.type || "text").toLowerCase();
    return type === "text" || type === "search" || type === "tel" || type === "number" || type === "";
  }

  function moveInputScore(el, active) {
    let score = 0;
    const blob = [el.placeholder, el.getAttribute?.("aria-label"), el.name, el.id, el.getAttribute?.("data-testid")].join(" ");
    if (/scan|barcode|container|drop|location|tote|lpn|bin/i.test(blob)) score += 8;
    if (el === active) score += 12;
    return score;
  }

  function moveScanInput() {
    const active = moveDeepActive(document);
    const found = [];
    moveEachRoot((root) => {
      root.querySelectorAll("input, textarea, [contenteditable='true']").forEach((el) => {
        if (moveTextField(el) && moveVisible(el) && !el.disabled && !el.readOnly) found.push(el);
      });
    });
    found.sort((a, b) => moveInputScore(b, active) - moveInputScore(a, active));
    return found[0] || null;
  }

  function moveScanTarget() {
    const active = moveDeepActive(document);
    if (moveTextField(active) && moveVisible(active)) return active;
    return moveScanInput() || active || document.body || document.documentElement;
  }

  function moveKeyCode(ch) {
    if (ch === "Enter") return 13;
    if (ch === "Escape") return 27;
    if (/^[a-zA-Z]$/.test(ch)) return ch.toUpperCase().charCodeAt(0);
    return ch.charCodeAt(0);
  }

  function moveKeyName(ch) {
    if (ch === "Escape") return "Escape";
    if (/^[a-zA-Z]$/.test(ch)) return "Key" + ch.toUpperCase();
    if (/^[0-9]$/.test(ch)) return "Digit" + ch;
    if (ch === "-" || ch === "_") return "Minus";
    if (ch === ".") return "Period";
    return "";
  }

  function fireMoveKey(target, ch) {
    const view = target.ownerDocument?.defaultView || pageWindow;
    const keyCode = moveKeyCode(ch);
    const types = ch === "Escape" ? ["keydown", "keyup"] : ["keydown", "keypress", "keyup"];
    types.forEach((type) => {
      const keypress = type === "keypress";
      const init = {
        key: ch,
        code: ch === "Enter" ? "Enter" : moveKeyName(ch),
        bubbles: true,
        cancelable: true,
        composed: true,
        keyCode,
        which: keypress && ch !== "Enter" ? ch.charCodeAt(0) : keyCode,
        charCode: keypress ? ch.charCodeAt(0) : 0,
      };
      let event;
      try {
        event = new view.KeyboardEvent(type, init);
      } catch {
        event = new KeyboardEvent(type, init);
      }
      try {
        Object.defineProperty(event, "keyCode", { configurable: true, get: () => keyCode });
        Object.defineProperty(event, "which", { configurable: true, get: () => init.which });
        Object.defineProperty(event, "charCode", { configurable: true, get: () => init.charCode });
      } catch {
        /* The browser locked the event fields. */
      }
      target.dispatchEvent(event);
    });
  }

  function moveSetField(el, value) {
    const view = el.ownerDocument?.defaultView || pageWindow;
    const text = cellText(value);
    try {
      el.focus();
    } catch {
      /* The scan field cannot take focus. The value is still set. */
    }
    if (el.isContentEditable) {
      el.textContent = text;
      el.dispatchEvent(new view.InputEvent("input", { bubbles: true, data: text, inputType: "insertText" }));
      return;
    }
    const proto = el.tagName === "TEXTAREA" ? view.HTMLTextAreaElement.prototype : view.HTMLInputElement.prototype;
    const setter = Object.getOwnPropertyDescriptor(proto, "value")?.set;
    if (setter) setter.call(el, text);
    else el.value = text;
    el.dispatchEvent(new view.InputEvent("input", { bubbles: true, data: text, inputType: "insertText" }));
    el.dispatchEvent(new view.Event("change", { bubbles: true }));
  }

  function fcMenuControl(node) {
    const el = node instanceof Element ? node : node?.parentElement;
    if (!el?.closest) return null;
    const control = el.closest("a, button, [role='button'], [role='link']");
    if (!control || control.closest?.("#dz-batch-panel, [id^='plf-']")) return null;
    const href = String(control.href || control.getAttribute("href") || "");
    const label = cellText(control.innerText || control.getAttribute("aria-label") || control.getAttribute("title")).toLowerCase();
    if (/fcmenu/i.test(href) || label === "menu") return control;
    return null;
  }

  function disarmFcMenuControls() {
    moveEachRoot((root) => {
      if (!root.querySelectorAll) return;
      root.querySelectorAll("a, button, [role='button'], [role='link']").forEach((el) => {
        if (!fcMenuControl(el)) return;
        const href = el.getAttribute("href");
        if (href) {
          el.setAttribute("data-plf-href", href);
          el.removeAttribute("href");
        }
        el.setAttribute("tabindex", "-1");
      });
    });
  }

  function blockFcMenuOpen() {
    if (blockFcMenuOpen.armed) return;
    blockFcMenuOpen.armed = true;
    const stop = (event) => {
      if (!fcMenuControl(event.target)) return;
      event.preventDefault();
      event.stopPropagation();
      rememberDropzone({ step: "menu-blocked" });
    };
    document.addEventListener("click", stop, true);
    document.addEventListener("auxclick", stop, true);
    document.addEventListener("keydown", stop, true);
    document.addEventListener("keyup", stop, true);
    const nativeOpen = pageWindow.open;
    pageWindow.open = function(url, ...rest) {
      if (/fcmenu/i.test(String(url || ""))) {
        rememberDropzone({ step: "menu-blocked", dropzone: String(url || "") });
        return null;
      }
      return nativeOpen.call(pageWindow, url, ...rest);
    };
  }

  function movePageFocus() {
    const docs = [];
    moveEachRoot((root) => {
      const doc = root.nodeType === 9 ? root : root.ownerDocument;
      if (doc && !docs.includes(doc)) docs.push(doc);
    });
    if (!docs.includes(document)) docs.unshift(document);
    let fallback = document.body || document.documentElement;
    for (const doc of docs) {
      const el = moveDeepActive(doc);
      if (!el || moveOwnUi(el)) continue;
      if (el === doc.body || el === doc.documentElement) {
        fallback = el;
        continue;
      }
      return el;
    }
    return fallback;
  }

  async function burstMoveScan(text, label) {
    const code = cellText(text);
    const name = label || code;
    paintMoveBadge("Sending " + name);
    try { pageWindow.focus(); } catch { /* The browser kept this tab in the background. */ }
    disarmFcMenuControls();
    const active = document.activeElement;
    if (moveOwnUi(active) && typeof active.blur === "function") active.blur();
    const target = movePageFocus();
    if (!target) return;
    for (const ch of [...Array.from(code), "Enter"]) fireMoveKey(target, ch);
  }

  function moveOwnUi(el) {
    return Boolean(el?.closest?.("[id^='plf-']") || (el?.id && String(el.id).startsWith("plf-")));
  }

  function movePress(el) {
    if (!el) return;
    const view = el.ownerDocument?.defaultView || pageWindow;
    const opts = { bubbles: true, cancelable: true, view };
    ["pointerdown", "mousedown", "pointerup", "mouseup", "click"].forEach((type) => {
      try {
        const Ctor = type.startsWith("pointer") && view.PointerEvent ? view.PointerEvent : view.MouseEvent;
        el.dispatchEvent(new Ctor(type, opts));
      } catch {
        /* This page does not accept that pointer event. */
      }
    });
    try { el.click(); } catch { /* The control could not be clicked. */ }
  }

  function moveClickButton(label) {
    const want = cellText(label).toLowerCase();
    if (!want) return false;
    let clicked = false;
    moveEachRoot((root) => {
      if (clicked || !root.querySelectorAll) return;
      root.querySelectorAll("button, a, [role='button'], [role='link'], input[type='button'], input[type='submit'], div, span, li, label").forEach((el) => {
        if (clicked || !moveVisible(el) || moveOwnUi(el)) return;
        const text = cellText(el.innerText || el.value || el.getAttribute?.("aria-label")).toLowerCase().replace(/[^a-z0-9 ]+/g, " ").replace(/\s+/g, " ").trim();
        if (text !== want && !text.startsWith(want + " ")) return;
        if (text.length > 40) return;
        const clickable = el.closest("button, a, [role='button'], [role='link']") || el;
        movePress(clickable);
        clicked = true;
      });
    });
    return clicked;
  }

  function paintMoveBadge(text) {
    if (!isMoveApp || !document.documentElement) return;
    let el = document.getElementById("plf-move-badge");
    if (!el) {
      el = document.createElement("div");
      el.id = "plf-move-badge";
      el.style.cssText = "display:none !important;";
      document.documentElement.appendChild(el);
    }
    el.textContent = text;
    const status = document.getElementById("dz-status");
    if (status) status.textContent = text;
  }

  function mountMoveBatchPanel(container, dropzone) {
    const paint = () => {
      if (!document.documentElement) return;
      if (!document.getElementById("dz-batch-style")) {
        const style = document.createElement("style");
        style.id = "dz-batch-style";
        style.textContent = "#dz-batch-panel{display:none !important;}";
        document.documentElement.appendChild(style);
      }
      let panel = document.getElementById("dz-batch-panel");
      if (!panel) {
        panel = document.createElement("div");
        panel.id = "dz-batch-panel";
        panel.innerHTML = "<header><b>Dropzone Batch</b><span class=\"dz-ver\">running</span></header><div class=\"dz-body\"><label>Dropzone</label><input id=\"dz-dropzone\" type=\"text\" readonly><label>Containers</label><textarea id=\"dz-containers\" readonly></textarea><div class=\"dz-status\" id=\"dz-status\">Starting the scan.</div></div>";
        (document.body || document.documentElement).appendChild(panel);
      }
      const dz = document.getElementById("dz-dropzone");
      const box = document.getElementById("dz-containers");
      if (dz && dropzone) dz.value = dropzone;
      if (box && container) box.value = container;
    };
    paint();
    if (!document.body) document.addEventListener("DOMContentLoaded", paint, { once: true });
  }

  function moveWorkflowChoices() {
    const out = [];
    const seen = new Set();
    moveEachRoot((root) => {
      if (!root.querySelectorAll) return;
      root.querySelectorAll("a, button, [role='button'], [role='link'], li, div, span, label, option").forEach((el) => {
        if (moveOwnUi(el)) return;
        const select = el.tagName === "OPTION" ? el.closest("select") : null;
        if (select) {
          if (!moveVisible(select)) return;
        } else if (!moveVisible(el)) return;
        const text = cellText(el.innerText || el.textContent || el.getAttribute?.("aria-label")).replace(/\s+/g, " ");
        if (!text || text.length > 80 || moveStatusNoise(text)) return;
        const href = el.href || el.getAttribute?.("href") || "";
        const key = (text + "|" + href).toLowerCase();
        if (seen.has(key)) return;
        seen.add(key);
        out.push({ text, href, el, select });
      });
    });
    return out;
  }

  function moveChoiceKey(choice) {
    return (cellText(choice?.text) + "|" + cellText(choice?.href)).toLowerCase();
  }

  function moveActivateChoice(pick) {
    if (!pick?.el) return;
    if (pick.select) {
      const view = pick.select.ownerDocument?.defaultView || pageWindow;
      pick.select.value = pick.el.value;
      pick.el.selected = true;
      pick.select.dispatchEvent(new view.Event("input", { bubbles: true }));
      pick.select.dispatchEvent(new view.Event("change", { bubbles: true }));
      return;
    }
    const clickable = pick.el.closest?.("button, a, [role='button'], [role='link']") || pick.el;
    movePress(clickable);
  }

  async function moveLeavePalletWorkflow() {
    const screen = moveScreenText();
    if (movePageReady(location.href, document.title, screen, document.readyState)) return null;
    const pallet = /scan source pallet|scan a pallet|scan destination pallet|not of appropriate type/i.test(screen);
    const claim = GM_getValue("plf.dropzoneClaim", null);
    const jobN = Number(claim?.n) || 0;
    const prior = GM_getValue("plf.dropzoneWorkflow", null);
    if (prior && Number(prior.n) === jobN && Date.now() - (Number(prior.t) || 0) < 60000) {
      if (pallet) return { ok: false, error: "Workflow still wants a pallet", detail: cellText(prior.name) };
      return null;
    }
    if (!pallet && !/select workflow/i.test(screen)) return null;
    const namedChoice = (choices, allowNeutral) => {
      const labels = choices.map((choice) => choice.text);
      const name = allowNeutral
        ? moveWorkflowPick(labels)
        : labels
          .map((text) => ({ text, score: moveWorkflowScore(text) }))
          .filter((item) => item.score > 0)
          .sort((a, b) => b.score - a.score || a.text.localeCompare(b.text))[0]?.text;
      return name ? choices.find((choice) => cellText(choice.text) === name) : null;
    };
    let seen = moveWorkflowChoices();
    let pick = namedChoice(seen, false);
    const before = new Set(seen.filter((choice) => !choice.select).map(moveChoiceKey));
    if (!pick) {
      paintMoveBadge("Opening the workflow list");
      try { pageWindow.focus(); } catch { /* The browser kept this tab in the background. */ }
      moveClickButton("Select workflow");
      for (let i = 0; i < 12 && !pick; i += 1) {
        await sleep(300);
        seen = moveWorkflowChoices().filter((choice) => choice.select || !before.has(moveChoiceKey(choice)));
        pick = namedChoice(seen, true);
      }
    }
    if (!pick) {
      const labels = seen.map((choice) => choice.text).filter((text) => !moveChromeLabel(text)).slice(0, 12).join(" | ");
      const fallback = seen.map((choice) => choice.text).slice(0, 12).join(" | ");
      return {
        ok: false,
        error: "No container workflow in the list",
        detail: clip(labels || fallback || screen, 240),
      };
    }
    paintMoveBadge("Opening " + pick.text);
    rememberDropzone({ step: "workflow", workflow: pick.text });
    GM_setValue("plf.dropzoneWorkflow", { n: jobN, name: pick.text, t: Date.now() });
    const href = cellText(pick.href);
    let sameJob = false;
    try {
      sameJob = href && new URL(href, location.href).searchParams.get("jobId") === new URL(location.href).searchParams.get("jobId");
    } catch {
      sameJob = false;
    }
    if (href && /jobId=\d+/i.test(href) && !sameJob) {
      GM_setValue("plf.dropzoneClaim", {
        n: jobN,
        t: Date.now(),
        href: location.href,
      });
      location.assign(href);
      return { switching: true, ok: false, error: "Opening " + pick.text };
    }
    moveActivateChoice(pick);
    await sleep(800);
    return { stayed: true };
  }

  async function waitForMoveReady() {
    const start = Date.now();
    while (Date.now() - start < 20000) {
      noteMoveLanded();
      const text = moveScreenText();
      if (/scan was unsuccessful|not of appropriate type/i.test(text)) {
        const reloaded = Number(GM_getValue("plf.dropzoneReload", 0)) || 0;
        if (Date.now() - reloaded > 20000) {
          GM_setValue("plf.dropzoneReload", Date.now());
          paintMoveBadge("Refreshing the scan page");
          location.assign(MOVE_URL);
          return { switching: true, ok: false, error: "Refreshing the scan page" };
        }
        paintMoveBadge("The page is showing a scan error. Leaving it on screen.");
        await sleep(2000);
        return { ok: false, error: "Page is showing a scan error", detail: clip(text, 240) };
      }
      if (movePageReady(location.href, document.title, text, document.readyState)) {
        paintMoveBadge("Scan screen is ready");
        try { pageWindow.focus(); } catch { /* The browser kept this tab in the background. */ }
        return { ok: true, detail: clip(moveScreenText(), 240) };
      }
      paintMoveBadge("Waiting for the scan screen");
      await sleep(80);
    }
    return {
      ok: false,
      error: "Move page was not ready",
      detail: clip(location.href + " " + moveScreenText(), 240),
    };
  }

  async function waitForMoveToken(beforeRaw, token, container) {
    const start = Date.now();
    let last = moveStableText(beforeRaw);
    let stableAt = 0;
    let saw = false;
    while (Date.now() - start < 8000) {
      const raw = moveScreenText();
      const sig = moveStableText(raw);
      const verdict = container
        ? moveDropAccepted(beforeRaw, raw, token, container)
        : moveBatchContainerAccepted(beforeRaw, raw);
      if (sig !== last) {
        last = sig;
        saw = true;
        stableAt = Date.now();
      } else if (saw && stableAt && Date.now() - stableAt >= 250) {
        return { ...verdict, detail: clip(raw, 240) };
      }
      if (verdict.ok && saw && stableAt && Date.now() - stableAt >= 250) {
        return { ...verdict, detail: clip(raw, 240) };
      }
      await sleep(40);
    }
    const raw = moveScreenText();
    const verdict = container
      ? moveDropAccepted(beforeRaw, raw, token, container)
      : moveBatchContainerAccepted(beforeRaw, raw);
    return { ...verdict, detail: clip(raw, 240) };
  }

  async function dismissMoveRejection() {
    const before = moveStableText(moveScreenText());
    if (!moveClickButton("Continue")) {
      const target = movePageFocus();
      if (target) fireMoveKey(target, "c");
    }
    const start = Date.now();
    while (Date.now() - start < 2000) {
      if (moveStableText(moveScreenText()) !== before) return true;
      await sleep(80);
    }
    return false;
  }

  async function performDropzone(container, dropzone) {
    mountMoveBatchPanel(container, dropzone);
    rememberDropzone({ container, dropzone, step: "waiting" });
    const ready = await waitForMoveReady();
    if (!ready.ok) return ready;
    noteMoveCheckAttempt();
    paintMoveBadge("1/1 scan container " + container);
    rememberDropzone({ container, dropzone, step: "tote" });
    const beforeRaw = moveScreenText();
    await burstMoveScan(container, container);
    const first = await waitForMoveToken(beforeRaw, container);
    paintMoveBadge(first.ok ? "Tote accepted: " + container : "Container was not scanned");
    if (!first.ok) {
      if (first.error !== "Page did not change") await dismissMoveRejection();
      return { ok: false, error: first.error || "Container was not scanned", detail: first.detail || "" };
    }
    await sleep(200);
    const midRaw = moveScreenText();
    if (/move was unsuccessful|action failed/i.test(midRaw)) {
      await dismissMoveRejection();
      return { ok: false, error: "The move failed", detail: clip(midRaw, 240) };
    }
    paintMoveBadge("1/1 scan dropzone " + dropzone);
    rememberDropzone({ container, dropzone, step: "dropzone" });
    await burstMoveScan(dropzone, dropzone);
    const second = await waitForMoveToken(midRaw, dropzone, container);
    paintMoveBadge(second.ok ? "Dropzone accepted: " + dropzone : "Dropzone stopped: " + (second.error || "not accepted"));
    const detail = second.detail || first.detail || "";
    if (/fcmenu/i.test(location.href)) return { ok: false, error: "FC Menu opened", detail };
    if (!moveIsScanPage(location.href, document.title)) return { ok: false, error: "Left the scan page", detail };
    if (!second.ok) {
      if (second.error !== "Page did not change") await dismissMoveRejection();
      return { ok: false, error: second.error || "Page did not say Move Successful", detail };
    }
    return { ok: true, error: "", detail };
  }

  let moveWorkerStarted = false;
  let moveWorkerAt = 0;
  let moveSawJob = false;
  let moveBeatTimer = 0;
  let moveDrainTimer = 0;
  const moveTabId = Math.random().toString(36).slice(2);
  let moveArmedClose = false;
  let moveOwnedByScript = false;
  function scriptMoveTabOwned() {
    try {
      if (sessionStorage.getItem("plf.scriptMoveOwner") === "1") return true;
    } catch {
      /* This tab cannot keep its own mark. */
    }
    const offer = GM_getValue("plf.scriptMoveOpen", null);
    if (!offer || offer.owner || Date.now() - Number(offer.t) > 20000) return false;
    GM_setValue("plf.scriptMoveOpen", { ...offer, owner: moveTabId });
    const held = GM_getValue("plf.scriptMoveOpen", null);
    if (!held || held.owner !== moveTabId) return false;
    try { sessionStorage.setItem("plf.scriptMoveOwner", "1"); } catch { /* The next page in this tab still has the claim. */ }
    return true;
  }
  function scriptedDropPending() {
    const pack = GM_getValue(KEYS.dropzoneQueue, null);
    const cursor = Number(GM_getValue(KEYS.dropzoneCursor, 0)) || 0;
    return (Array.isArray(pack?.jobs) ? pack.jobs : []).some((job) => job && Number(job.n) > cursor);
  }
  function armMoveClose() {
    if (!moveSuccessOnScreen()) moveArmedClose = true;
  }
  function moveSuccessOnScreen() {
    const nodes = document.querySelectorAll("span.success-step-value");
    for (const node of nodes) {
      if (/move successful/i.test(node.textContent || "")) return true;
    }
    return false;
  }
  async function closeMoveTabWhenDone() {
    if (!moveOwnedByScript) return;
    const succeeded = moveSuccessOnScreen();
    if (!succeeded) return;
    if (closeMoveTabWhenDone.closing) return;
    closeMoveTabWhenDone.closing = true;
    clearInterval(moveBeatTimer);
    clearInterval(moveDrainTimer);
    paintMoveBadge("Done. Closing this tab.");
    rememberDropzone({ step: "closing", detail: succeeded ? "Move Successful" : "" });
    GM_setValue(KEYS.dropzoneHeartbeat, 0);
    await sleep(300);
    try { window.close(); } catch { /* The browser kept this tab open. */ }
    try { pageWindow.close(); } catch { /* The page window stayed open. */ }
    setTimeout(() => {
      try { window.close(); } catch { /* The browser kept this tab open. */ }
    }, 400);
  }

  async function drainDropzones() {
    if (Number(GM_getValue("plf.moveCheckHold", 0)) > 0) return;
    if (drainDropzones.working) return;
    drainDropzones.working = true;
    try {
      let dropSucceeded = false;
      for (;;) {
        const pack = GM_getValue(KEYS.dropzoneQueue, null);
        const cursor = Number(GM_getValue(KEYS.dropzoneCursor, 0)) || 0;
        const jobs = (Array.isArray(pack?.jobs) ? pack.jobs : [])
          .filter((job) => job && Number(job.n) > cursor)
          .sort((a, b) => Number(a.n) - Number(b.n));
        if (!jobs.length) break;
        const job = jobs[0];
        if (job.t && Date.now() - Number(job.t) > 3 * 60 * 1000) {
          GM_setValue(KEYS.dropzoneCursor, Number(job.n));
          rememberDropzone({
            container: job.container,
            dropzone: job.dropzone,
            step: "not sent",
            error: "The drop did not finish",
          });
          continue;
        }
        moveSawJob = true;
        const claim = GM_getValue("plf.dropzoneClaim", null);
        if (claim && claim.tab && claim.tab !== moveTabId && Number(claim.n) === Number(job.n) && Date.now() - (Number(claim.t) || 0) < 25000) return;
        GM_setValue("plf.dropzoneClaim", { n: Number(job.n), t: Date.now(), tab: moveTabId, href: location.href });
        await sleep(60);
        const held = GM_getValue("plf.dropzoneClaim", null);
        if (!held || held.tab !== moveTabId || Number(held.n) !== Number(job.n)) return;
        let result = { ok: false, error: "Dropzone failed" };
        try {
          result = await performDropzone(job.container, job.dropzone);
        } catch (err) {
          result = { ok: false, error: String(err?.message || err) };
        }
        if (result?.switching) return;
        GM_setValue(KEYS.dropzoneCursor, Number(job.n));
        GM_setValue(KEYS.dropzoneStatus, {
          n: job.n,
          container: job.container,
          dropzone: job.dropzone,
          ok: Boolean(result.ok),
          error: result.error || "",
          detail: clip(result.detail || "", 240),
          t: Date.now(),
        });
        dropSucceeded = Boolean(result.ok);
        if (!result.ok) break;
      }
      if (dropSucceeded) await closeMoveTabWhenDone();
    } finally {
      drainDropzones.working = false;
    }
  }

  function startMoveDropzoneWorker() {
    if (!moveWorkerStarted) {
      moveWorkerStarted = true;
      moveOwnedByScript = scriptMoveTabOwned();
      moveWorkerAt = Date.now();
      blockFcMenuOpen();
      const maybeCloseMoveTab = () => {
        if (closeMoveTabWhenDone.closing) return true;
        armMoveClose();
        if (!moveTabShouldClose({
          success: moveSuccessOnScreen(),
          armed: moveArmedClose,
          working: drainDropzones.working === true,
          scriptOwned: moveOwnedByScript === true,
          pending: scriptedDropPending(),
        })) return false;
        closeMoveTabWhenDone();
        return true;
      };
      const beat = () => {
        if (maybeCloseMoveTab()) return;
        disarmFcMenuControls();
        noteMoveLanded();
        GM_setValue(KEYS.dropzoneHeartbeat, Date.now());
        const pack = GM_getValue(KEYS.dropzoneQueue, null);
        const cursor = Number(GM_getValue(KEYS.dropzoneCursor, 0)) || 0;
        const job = (Array.isArray(pack?.jobs) ? pack.jobs : []).find((item) => item && Number(item.n) > cursor);
        if (job) mountMoveBatchPanel(job.container, job.dropzone);
        if (drainDropzones.working) return;
        const text = moveScreenText();
        paintMoveBadge(movePageReady(location.href, document.title, text, document.readyState) ? "Ready to scan a container" : "Move App is open");
      };
      beat();
      moveBeatTimer = setInterval(beat, HEARTBEAT_MS);
      moveDrainTimer = setInterval(() => {
        if (maybeCloseMoveTab()) return;
        drainDropzones();
      }, 1000);
      GM_addValueChangeListener(KEYS.dropzoneQueue, () => {
        drainDropzones();
      });
      GM_addValueChangeListener(KEYS.dropzoneNudge, () => {
        try { pageWindow.focus(); } catch { /* The browser kept this tab in the background. */ }
        drainDropzones();
      });
    }
    drainDropzones();
  }

  function startPeculiarWorker() {
    GM_setValue(KEYS.heartbeat, Date.now());
    setInterval(() => GM_setValue(KEYS.heartbeat, Date.now()), HEARTBEAT_MS);
    GM_addValueChangeListener(KEYS.request, async (_n, _o, req) => {
      if (!req?.nonce || !req.containerId) return;
      try {
        const result = await searchPeculiar(req.containerId);
        GM_setValue(KEYS.response, { nonce: req.nonce, t: Date.now(), result });
      } catch (err) {
        GM_setValue(KEYS.response, {
          nonce: req.nonce,
          t: Date.now(),
          result: { ok: false, error: "EXCEPTION", notes: String(err.message || err) },
        });
      }
    });
  }

  function dash(v) {
    const s = cellText(v);
    return s ? escapeHtml(s) : "<span class='empty'>—</span>";
  }

  function fcResearchUrl(sku) {
    return `https://qifcr.na.aftx.amazonoperations.app/MEM3/results?s=${encodeURIComponent(sku)}`;
  }

  function skuLink(sku) {
    const text = cellText(sku);
    if (!text) return "<span class='empty'>—</span>";
    const href = fcResearchUrl(text);
    return `<a class="sku" href="${escapeHtml(href)}" target="_blank" rel="noopener" title="Search ${escapeHtml(text)} in FcResearch">${escapeHtml(text)}</a>`;
  }

  function loadHistory(alias) {
    const pack = GM_getValue(KEYS.history, null);
    if (!pack || pack.day !== fileDate() || pack.alias !== alias || !Array.isArray(pack.rows)) return [];
    return pack.rows.map((row) => {
      if (!row?.result?.raw) return row;
      const result = { ...row.result };
      delete result.raw;
      return { ...row, result };
    });
  }

  function saveHistory(alias, rows) {
    GM_setValue(KEYS.history, { day: fileDate(), alias, rows: rows.slice(0, 800), t: Date.now() });
  }

  function uiPixelRatio() {
    const ratio = Number(pageWindow.devicePixelRatio || window.devicePixelRatio || 1);
    return ratio > 0 ? ratio : 1;
  }

  function panelBoost() {
    const saved = Number(GM_getValue(KEYS.panelSize, 1));
    if (saved === 1.25 || saved === 1.5) return saved;
    return 1;
  }

  function panelStartsOpen() {
    return GM_getValue(KEYS.panelOpen, true) !== false;
  }

  // Lay the panel out in device pixels, then scale it back onto the window.
  // Boost 1 matches a 100% screen. 1.25 and 1.5 make that same panel bigger.
  function paintPanelScale(el) {
    if (!el) return;
    const ratio = uiPixelRatio();
    const boost = panelBoost();
    const fit = boost / ratio;
    el.style.setProperty("--plf-dpr", String(ratio));
    el.style.setProperty("--plf-boost", String(boost));
    el.style.setProperty("--plf-vw", `${pageWindow.innerWidth * ratio}px`);
    el.style.setProperty("--plf-vh", `${pageWindow.innerHeight * ratio}px`);
    if (Math.abs(ratio - 1) < 0.02 && Math.abs(boost - 1) < 0.02) {
      el.style.setProperty("--plf-place", "0px");
      el.style.setProperty("--plf-stage-transform", "none");
      el.style.setProperty("--plf-scale", "none");
      return;
    }
    el.style.setProperty("--plf-place", "50%");
    el.style.setProperty("--plf-stage-transform", `translate(-50%, -50%) scale(${fit})`);
    el.style.setProperty("--plf-scale", `scale(${fit})`);
  }

  function syncPanelScale() {
    ["plf-scan-host", "plf-old-script", "plf-update", "plf-boot-error"].forEach((id) => {
      paintPanelScale(document.getElementById(id));
    });
  }

  function watchPanelScale() {
    if (watchPanelScale.armed) return;
    watchPanelScale.armed = true;
    const refresh = () => syncPanelScale();
    pageWindow.addEventListener("resize", refresh);
    if (pageWindow.visualViewport) pageWindow.visualViewport.addEventListener("resize", refresh);
    let media = null;
    const onMedia = () => {
      syncPanelScale();
      armMedia();
    };
    const armMedia = () => {
      if (media) media.removeEventListener("change", onMedia);
      media = pageWindow.matchMedia(`(resolution: ${uiPixelRatio()}dppx)`);
      media.addEventListener("change", onMedia);
    };
    armMedia();
  }

  async function copyDebugText() {
    const payload = {
      version: VERSION,
      at: nowIso(),
      href: location.href,
      userAgent: navigator.userAgent,
      devicePixelRatio: uiPixelRatio(),
      panelSize: panelBoost(),
      panelOpen: panelStartsOpen(),
      innerWidth: pageWindow.innerWidth,
      innerHeight: pageWindow.innerHeight,
      host,
      lastError,
      lastDebug,
      peculiarConnected: peculiarFresh(),
      fileOk,
      session: GM_getValue(KEYS.session, null),
      location: selectedLocation,
      customLocations,
      focus: focusNote,
      sosCache: {
        alias: sosCache.alias,
        day: sosCache.day,
        name: sosCache.name,
        records: (sosCache.records || []).length,
        sheets: (sosCache.book?.sheets || []).map((sheet) => ({ name: sheet.name, rows: sheet.rows.length })),
      },
      menu: GM_getValue("plf.menuShot", null),
      moveCheck: {
        slot: halfHourSlot(Date.now()),
        done: moveCheckDone(GM_getValue(KEYS.moveChecks, null), Date.now()),
        slots: GM_getValue(KEYS.moveChecks, null),
      },
      queued: scanQueueLen,
      recent: recent.slice(0, 8).map((r) => ({ t: r.t, id: r.id, age: r.age, sku: r.sku, status: r.status })),
      dropzone: dropzoneDebugView({
        ask: GM_getValue(KEYS.dropzoneAsk, false) === true,
        saved: loadSavedDropzones(),
        trace: GM_getValue(KEYS.dropzoneTrace, null),
        queue: GM_getValue(KEYS.dropzoneQueue, null),
        cursor: GM_getValue(KEYS.dropzoneCursor, 0),
        status: GM_getValue(KEYS.dropzoneStatus, null),
        heartbeat: GM_getValue(KEYS.dropzoneHeartbeat, 0),
        tried: GM_getValue(KEYS.dropzoneTried, null),
        landed: GM_getValue(KEYS.dropzoneLanded, null),
        target: MOVE_URL,
        now: Date.now(),
      }),
    };
    const text = JSON.stringify(payload, null, 2);
    let copied = false;
    try {
      GM_setClipboard(text, "text");
      copied = true;
    } catch {
      try {
        await navigator.clipboard.writeText(text);
        copied = true;
      } catch {
        copied = false;
      }
    }
    return { text, copied };
  }

  function startScanner() {
    if (document.getElementById("plf-scan-host")) return;
    const hostEl = document.createElement("div");
    hostEl.id = "plf-scan-host";
    hostEl.style.setProperty("position", "fixed", "important");
    hostEl.style.setProperty("inset", "0", "important");
    hostEl.style.setProperty("z-index", "2147483646", "important");
    hostEl.style.setProperty("pointer-events", "none", "important");
    hostEl.style.setProperty("overflow", "hidden", "important");
    hostEl.style.setProperty("font-family", "Segoe UI, system-ui, sans-serif", "important");
    paintPanelScale(hostEl);
    if (!panelStartsOpen()) hostEl.classList.add("closed");
    const shadow = hostEl.attachShadow({ mode: "open" });
    shadow.innerHTML = `
      <style>
        :host {
          all: initial;
          position: fixed !important;
          inset: 0 !important;
          z-index: 2147483646 !important;
          display: block !important;
          pointer-events: none !important;
          overflow: hidden !important;
          --plf-dpr: 1;
          --plf-vw: 100vw;
          --plf-vh: 100vh;
        }
        .plf-stage {
          position: absolute; left: var(--plf-place, 0px); top: var(--plf-place, 0px);
          width: var(--plf-vw); height: var(--plf-vh);
          transform: var(--plf-stage-transform, none);
          transform-origin: center center;
          pointer-events: none;
          container: plf / inline-size;
        }
        .plf-fab-dock {
          position: absolute; right: 0; bottom: 0; width: 0; height: 0; z-index: 2;
          transform: var(--plf-scale, none);
          transform-origin: bottom right;
          pointer-events: none;
        }
        * { box-sizing: border-box; font-family: "Segoe UI", system-ui, sans-serif; }
        .wrap {
          position: absolute; inset: 0;
          display: flex; align-items: center; justify-content: center;
          pointer-events: none;
        }
        .backdrop { position: absolute; inset: 0; background: #e7e9ee; pointer-events: none; }
        .modal {
          position: relative; z-index: 1;
          pointer-events: auto;
          width: min(860px, calc((var(--plf-vw) - 16px) / var(--plf-boost, 1)));
          max-height: calc((var(--plf-vh) - 16px) / var(--plf-boost, 1));
          display: flex; flex-direction: column;
          background: #ffffff; color: #111111; color-scheme: light;
          border: 1px solid #d8dee8; border-radius: 12px;
          box-shadow: 0 18px 50px rgba(0,0,0,.28);
          overflow: hidden;
          --plf-glow: transparent;
        }
        .modal::after {
          content: "";
          position: absolute; inset: 0; z-index: 0;
          border-radius: inherit; pointer-events: none;
          background: var(--plf-glow); opacity: 0;
        }
        .modal.glow::after { animation: plf-glow 1s linear 1; }
        @keyframes plf-glow {
          0% { opacity: 1; }
          100% { opacity: 0; }
        }
        .bar {
          display: flex; align-items: center; gap: 8px;
          min-height: 40px; padding: 6px 8px 6px 12px;
          background: #ffffff; border-bottom: 2px solid #111111;
        }
        .bar button, .clock, .lamps { flex: 0 0 auto; }
        .who {
          font-size: 12px; font-weight: 700; white-space: nowrap;
          overflow: hidden; text-overflow: ellipsis; max-width: 110px;
        }
        .brand {
          flex: 0 0 auto; display: flex; flex-direction: column;
          color: #111111; line-height: 1.15;
        }
        .brand-title {
          white-space: nowrap;
          font-size: 12px; font-weight: 800;
        }
        .brand-title span { font-weight: 700; }
        .brand-by {
          font-size: 9px; font-weight: 600; letter-spacing: .01em;
          opacity: .72; white-space: nowrap;
        }
        .lamps { display: flex; gap: 4px; flex: 0 0 auto; }
        .lamp {
          display: flex; align-items: center; gap: 4px;
          font-size: 11px; color: #111111; background: #ffffff;
          border: 1px solid #d8dee8; border-radius: 999px; padding: 2px 7px;
        }
        .dot { width: 7px; height: 7px; border-radius: 50%; background: #6b7785; }
        .ok .dot { background: #3dd68c; }
        .bad .dot { background: #ff5d5d; }
        .counts {
          flex: 1 1 auto; min-width: 0;
          font-size: 12px; color: #111111; white-space: nowrap;
          overflow: hidden; text-overflow: ellipsis;
        }
        .counts b { color: #111111; font-variant-numeric: tabular-nums; }
        .clock {
          flex: 0 0 auto; font-variant-numeric: tabular-nums;
          font-size: 13px; font-weight: 700; color: #111111;
        }
        button {
          border: 1px solid #d8dee8; border-radius: 7px; padding: 5px 8px; cursor: pointer;
          font-size: 12px; font-weight: 700; color: #111111; background: #ffffff;
        }
        button:hover { background: #f3f5f8; }
        #panelSize {
          flex: 0 0 auto; height: 28px; max-width: 118px;
          border: 1px solid #111111; border-radius: 7px;
          background: #ffffff; color: #111111;
          font-size: 12px; font-weight: 800; padding: 0 4px;
        }
        .x {
          width: 28px; height: 28px; padding: 0; border-radius: 7px;
          background: #b42318; color: #ffffff; border: 1px solid #b42318;
          font-size: 18px; line-height: 1;
        }
        .x:hover { background: #8f1c14; color: #ffffff; }
        .move-check {
          flex: 0 0 auto; height: 28px; display: inline-flex; align-items: center; justify-content: center;
          padding: 0 10px; border: 2px solid #111111; border-radius: 7px;
          background: #ffe14a; color: #111111; font-size: 12px; font-weight: 800;
          text-decoration: none;
        }
        .move-check:hover { background: #ffd000; color: #111111; }
        .scanrow {
          display: flex; align-items: center; gap: 8px;
          padding: 8px 10px; background: #ffffff;
          border-bottom: 2px solid #111111;
        }
        #location {
          flex: 0 0 2.6in; width: 2.6in; max-width: calc(var(--plf-vw) * 0.42 / var(--plf-boost, 1)); height: 38px;
          border: 1px solid #111111; border-radius: 8px;
          background: #ffffff; color: #111111; font-size: 14px; font-weight: 700; padding: 0 8px;
        }
        #delLoc { flex: 0 0 auto; height: 38px; }
        #delLoc:disabled { opacity: .4; cursor: default; }
        #q {
          flex: 1 1 auto; min-width: 0; width: auto;
          border: 2px solid #111111; background: #ffffff; color: #111111;
          border-radius: 8px; padding: 7px 10px; font-size: 22px; font-weight: 700;
          letter-spacing: .04em; outline: none;
        }
        .dzrow {
          display: flex; align-items: center; gap: 8px;
          padding: 6px 10px; background: #ffffff;
          border-bottom: 2px solid #111111;
        }
        .dzrow label {
          display: flex; align-items: center; gap: 6px;
          font-size: 12px; font-weight: 800; white-space: nowrap;
        }
        #dzStatus {
          flex: 1 1 180px; min-width: 0;
          font-size: 12px; font-weight: 700;
          overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
        }
        .dzpop {
          display: none; position: absolute; inset: 0; z-index: 6;
          align-items: center; justify-content: center;
          background: rgba(17, 17, 17, .35); pointer-events: auto;
        }
        .dzpop.open { display: flex; }
        .dzpop-card {
          width: min(520px, calc((var(--plf-vw) - 32px) / var(--plf-boost, 1)));
          display: flex; flex-direction: column; gap: 12px;
          padding: 16px; background: #ffffff; color: #111111;
          border: 3px solid #111111; border-radius: 12px;
          box-shadow: 0 18px 50px rgba(0,0,0,.35);
        }
        #dzPromptText { font-size: 18px; font-weight: 800; line-height: 1.3; }
        #dzCheck { display: none; flex-direction: column; gap: 8px; }
        #dzCheck.show { display: flex; }
        #dzCheckText { font-size: 15px; font-weight: 700; line-height: 1.35; }
        #dzCheckBtn {
          height: 42px; font-size: 16px; font-weight: 800;
          display: flex; align-items: center; justify-content: center;
          background: #ffe14a; color: #111111; border: 2px solid #111111;
          border-radius: 8px; text-decoration: none;
        }
        #dzCheckBtn:hover { background: #ffd000; color: #111111; }
        .dzpop-actions { display: flex; gap: 8px; }
        .dzpop-actions button { height: 42px; flex: 1; font-size: 16px; font-weight: 800; }
        #dzYes { background: #111111; color: #ffffff; border-color: #111111; }
        #q::placeholder, #filter::placeholder { color: #667085; }
        #q:focus { border-color: #111111; box-shadow: 0 0 0 3px rgba(17,17,17,.12); }
        .focusrow {
          display: grid; grid-template-columns: 1fr 1fr; gap: 8px;
          margin: 8px 10px 0; padding-bottom: 8px;
        }
        .ageboard, .locboard {
          display: flex; align-items: baseline; gap: 10px;
          min-width: 0; margin: 0; padding: 8px 12px;
          border: 2px solid #111111; border-radius: 8px; background: #ffffff; color: #111111;
          transition: background .2s linear, border-color .2s linear;
        }
        .age-kicker { font-size: 11px; letter-spacing: .08em; font-weight: 700; opacity: .8; white-space: nowrap; }
        .age-val {
          flex: 1 1 auto; min-width: 0;
          font-size: 26px; font-weight: 800; line-height: 1.1;
          font-variant-numeric: tabular-nums; letter-spacing: .01em;
          overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
        }
        .age-tag { font-size: 12px; font-weight: 800; letter-spacing: .12em; }
        .ready, .info { background: #ffffff; border: 1px solid #d8dee8; color: #111111; }
        .found { background: #e7f7ec; border: 1px solid #8dcea0; color: #111111; }
        .missing { background: #fdeceb; border: 1px solid #e7b0aa; color: #111111; }
        .error { background: #fff4e5; border: 1px solid #e6c48a; color: #111111; }
        .split {
          position: relative; z-index: 1;
          flex: 1 1 auto;
          min-height: 0;
          display: grid; grid-template-columns: minmax(0, 1.25fr) minmax(280px, .9fr);
          border-top: 2px solid #111111;
        }
        .ticket, .history {
          min-height: 0; display: flex; flex-direction: column;
          padding: 8px 10px 0;
        }
        .history { border-left: 2px solid #111111; padding-right: 8px; background: #ffffff; }
        .history table { table-layout: fixed; }
        .history th:nth-child(1), .history td:nth-child(1) { width: 52px; }
        .history th:nth-child(3), .history td:nth-child(3) { width: 72px; }
        .history th:nth-child(4), .history td:nth-child(4) { width: 44px; }
        .bar, .scanrow, .status, .focusrow, .identity, .foot { position: relative; z-index: 1; flex: 0 0 auto; }
        .identity {
          display: grid; grid-template-columns: repeat(2, minmax(0, 1fr));
          margin: 8px 10px 12px; padding: 0;
          font-size: 16px; font-weight: 800; line-height: 1.35;
          background: #ffffff; color: #111111;
          border: 2px solid #111111; border-radius: 8px;
          overflow: hidden;
        }
        .idcell {
          min-width: 0; padding: 8px 10px;
          overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
          border-right: 2px solid #111111;
        }
        .idcell:last-child { border-right: 0; }
        .identity a.sku { color: inherit; font-weight: 800; text-decoration: underline; }
        .lineswrap, .histwrap { min-height: 0; overflow: auto; max-height: min(240px, calc((var(--plf-vh) - 230px) / var(--plf-boost, 1))); }
        .histhead { display: flex; align-items: center; gap: 8px; margin-bottom: 6px; }
        .histhead span { font-size: 11px; letter-spacing: .12em; font-weight: 700; color: #111111; }
        #filter {
          flex: 1 1 auto; min-width: 0;
          border: 1px solid #d8dee8; background: #ffffff; color: #111111;
          border-radius: 6px; padding: 4px 8px; font-size: 12px;
        }
        .empty { color: #667085; font-weight: 500; }
        table { width: 100%; border-collapse: collapse; font-size: 12px; color: #111111; }
        th { text-align: left; color: #111111; font-weight: 650; padding: 2px 6px; border-bottom: 1px solid #e4e7ec; position: sticky; top: 0; background: #ffffff; z-index: 1; }
        td { padding: 3px 6px; border-bottom: 1px solid #eef1f5; font-variant-numeric: tabular-nums; }
        #lines tr.aged td { background: var(--row); color: var(--ink); }
        #lines a.sku { color: inherit; font-weight: 800; text-decoration: underline; }
        .histwrap tr { cursor: pointer; }
        .histwrap tr:hover { background: #f3f5f8; }
        .histwrap tr.active { background: #e7edf5; }
        .st-ok { color: #0d7a3f; font-weight: 700; }
        .st-miss { color: #b42318; font-weight: 700; }
        .st-err { color: #b54708; font-weight: 700; }
        .foot {
          display: flex; align-items: center; gap: 8px;
          min-height: 34px; padding: 6px 10px;
          border-top: 2px solid #111111; background: #ffffff;
          font-size: 12px; color: #111111;
        }
        .foot b { color: #111111; }
        #footMsg { flex: 1 1 auto; min-width: 0; white-space: normal; overflow-wrap: anywhere; }
        .status {
          margin: 8px 10px 0; padding: 10px 12px;
          border: 2px solid #111111; border-radius: 8px;
          background: #ffffff; color: #111111;
          font-size: 16px; font-weight: 800; line-height: 1.35;
          overflow-wrap: anywhere;
        }
        .status.found { background: #e8f6ec; border-color: #0b6b2f; }
        .status.missing, .status.error { background: #fff4f4; border-color: #b42318; }
        .locprompt, .dbg, .sharebox, .excelock, .accessdeny {
          display: none;
          position: fixed;
          left: 50%; top: 50%; transform: translate(-50%, -50%);
          max-width: calc((var(--plf-vw) - 24px) / var(--plf-boost, 1)); max-height: calc((var(--plf-vh) - 24px) / var(--plf-boost, 1));
          height: auto; overflow: auto; pointer-events: auto;
        }
        .locprompt.open, .dbg.open, .sharebox.open, .excelock.open, .accessdeny.open { display: block; }
        .locprompt, .sharebox, .excelock { z-index: 40; width: min(640px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1))); }
        .howto { margin: 0; padding-left: 28px; }
        .howto li { font-size: 18px; font-weight: 800; line-height: 1.35; margin: 8px 0; }
        .sharebox { z-index: 41; }
        .dbg { z-index: 50; width: min(640px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1))); }
        .excelock { z-index: 60; }
        .accessdeny { z-index: 70; width: min(720px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1))); }
        .locprompt-card {
          width: min(640px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1)));
          display: flex; flex-direction: column; gap: 8px;
          padding: 14px; background: #ffffff; color: #111111;
          border: 3px solid #111111; border-radius: 12px;
          box-shadow: 0 18px 50px rgba(0,0,0,.35);
        }
        .locprompt-title { font-size: 16px; font-weight: 800; }
        .locprompt-for { font-size: 13px; font-weight: 700; word-break: break-word; }
        .locprompt-list { display: grid; gap: 6px; overflow: auto; max-height: min(280px, calc(var(--plf-vh) * 0.46 / var(--plf-boost, 1))); }
        .locprompt-list button, .locprompt-actions button { text-align: left; }
        .locprompt-actions { display: flex; gap: 8px; }
        .locprompt-actions button { flex: 1; text-align: center; }
        .dbg-card {
          width: min(640px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1)));
          display: flex; flex-direction: column; gap: 8px;
          padding: 14px; background: #ffffff; color: #111111;
          border: 3px solid #111111; border-radius: 12px;
          box-shadow: 0 18px 50px rgba(0,0,0,.35);
        }
        .dbg-title { font-size: 16px; font-weight: 800; }
        #dbgText {
          width: 100%; min-height: 160px; max-height: min(360px, calc((var(--plf-vh) - 220px) / var(--plf-boost, 1))); resize: vertical;
          border: 1px solid #111111; border-radius: 8px; padding: 8px;
          background: #ffffff; color: #111111;
          font: 12px/1.4 Consolas, "Courier New", monospace;
        }
        .dbg-actions { display: flex; gap: 8px; justify-content: flex-end; }
        .sharebox-card {
          width: min(640px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1)));
          display: flex; flex-direction: column; gap: 10px;
          padding: 16px; background: #ffffff; color: #111111;
          border: 3px solid #111111; border-radius: 12px;
          box-shadow: 0 18px 50px rgba(0,0,0,.35);
        }
        .sharebox-title { font-size: 22px; font-weight: 900; }
        .sharebox-lead { margin: 0; font-size: 16px; font-weight: 700; line-height: 1.35; }
        .sharebox-url {
          font: 700 13px/1.4 Consolas, "Courier New", monospace;
          word-break: break-all;
          border: 2px solid #111111; border-radius: 8px; padding: 8px 10px;
          background: #f7f7f7; color: #111111;
        }
        #shareStatus { min-height: 1.3em; font-size: 15px; font-weight: 800; }
        #shareGo {
          height: 52px; font-size: 18px; font-weight: 900;
          background: #111111; color: #ffffff; border: 2px solid #111111;
        }
        #shareClose { height: 40px; font-weight: 800; }
        .excelock-card {
          width: min(640px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1)));
          display: flex; flex-direction: column; gap: 10px;
          padding: 16px; background: #ffffff; color: #111111;
          border: 3px solid #111111; border-radius: 12px;
          box-shadow: 0 18px 50px rgba(0,0,0,.35);
        }
        .excelock-title { font-size: 22px; font-weight: 900; }
        .excelock-file {
          font: 700 15px/1.4 Consolas, "Courier New", monospace;
          word-break: break-all;
          border: 1px solid #111111; border-radius: 8px; padding: 8px 10px;
        }
        .excelock-msg { font-size: 14px; font-weight: 700; }
        #excelockRetry {
          height: 42px; font-size: 16px; font-weight: 800; letter-spacing: .08em;
          background: #111111; color: #ffffff; border: 1px solid #111111;
        }
        #excelockRetry:disabled { opacity: .55; cursor: default; }
        .accessdeny-card {
          width: min(720px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1)));
          display: flex; flex-direction: column; gap: 12px;
          padding: 18px; background: #ffffff; color: #111111;
          border: 6px solid #111111; border-radius: 16px;
          box-shadow: 0 18px 50px rgba(0,0,0,.35);
        }
        .accessdeny-stop {
          font-size: 56px; font-weight: 900; letter-spacing: .08em; line-height: 1;
          background: #b42318; color: #ffffff; text-align: center; padding: 10px 12px;
        }
        .accessdeny-title { font-size: 30px; font-weight: 900; line-height: 1.15; text-align: center; }
        .accessdeny-file {
          font: 800 20px/1.35 Consolas, "Courier New", monospace;
          word-break: break-all;
          border: 4px solid #b42318; background: #fff4f4; padding: 10px 12px;
        }
        .accessdeny-steps { margin: 0; padding-left: 32px; }
        .accessdeny-steps li { font-size: 22px; font-weight: 800; line-height: 1.3; margin: 8px 0; }
        #accessMsg { font-size: 18px; font-weight: 800; line-height: 1.35; }
        #accessOpen, #accessRetry {
          height: 68px; font-size: 26px; font-weight: 900; letter-spacing: .04em;
          border: 4px solid #111111; cursor: pointer;
        }
        #accessOpen { background: #f5c518; color: #111111; }
        #accessRetry { background: #111111; color: #ffffff; }
        #accessOpen:disabled, #accessRetry:disabled { opacity: .55; cursor: default; }
        .fab {
          display: none; position: absolute; right: 18px; bottom: 18px; z-index: 2;
          pointer-events: auto;
          border-radius: 999px; padding: 12px 16px; cursor: pointer;
          background: #ffffff; color: #111111; border: 1px solid #111111; font-weight: 800; font-size: 14px;
          box-shadow: 0 10px 28px rgba(0,0,0,.4);
        }
        :host(.closed) .wrap { display: none; }
        :host(.closed) .fab { display: block; pointer-events: auto !important; }
        :host(.closed) { pointer-events: none !important; }
        @container plf (max-width: 720px) {
          .split, .focusrow { grid-template-columns: 1fr; }
          .history { border-left: 0; border-top: 2px solid #111111; }
          .modal { max-height: calc((var(--plf-vh) - 12px) / var(--plf-boost, 1)); }
          .lineswrap, .histwrap { max-height: min(160px, calc((var(--plf-vh) - 280px) / var(--plf-boost, 1))); }
        }
      </style>
      <div class="plf-stage" id="stage">
      <div class="wrap" id="wrap">
        <div class="backdrop" id="backdrop"></div>
        <div class="modal" id="modal">
          <div class="bar">
            <div class="brand"><div class="brand-title">${SCRIPT_NAME} <span>${VERSION}</span></div><div class="brand-by">developed by abelrigm</div></div>
            <div class="who" id="opTitle" title="${SCRIPT_NAME} ${VERSION}">Operator</div>
            <div class="lamps">
              <div class="lamp" id="lampPec" title="Inventory page"><span class="dot"></span>Page</div>
              <div class="lamp" id="lampSp" title="SharePoint"><span class="dot"></span>SP</div>
            </div>
            <div class="counts" id="counts"></div>
                <div class="clock" id="clock">00:00:00</div>
            <a id="moveCheck" class="move-check" href="${LOGIN_URL}" target="_blank" rel="noopener" title="Open IT Service Login, then the MEM3 menu. There cannot be another tab open with the move tool.">Check</a>
            <button id="share" type="button" title="Share the Tampermonkey install link">Share</button>
            <button id="debug" title="Copy debug JSON">Debug</button>
            <select id="panelSize" title="Panel size. Screen matches your display. +25% and +50% make this panel bigger.">
              <option value="1">Screen</option>
              <option value="1.25">+25%</option>
              <option value="1.5">+50%</option>
            </select>
              <button class="x" id="close" title="Close">×</button>
            </div>
          <div class="scanrow">
            <select id="location" title="Location"></select>
            <button id="delLoc" type="button" disabled title="Remove this custom location">Delete</button>
            <input id="q" type="text" placeholder="Scan Container - Do Not Type Here" autocomplete="off" spellcheck="false" />
            </div>
          <div class="dzrow">
            <label for="dzAsk"><input id="dzAsk" type="checkbox" /> Ask to dropzone</label>
            <div id="dzStatus">Off</div>
          </div>
          <div class="status ready" id="note">Ready</div>
          <div class="focusrow">
            <div class="ageboard" id="ageBoard">
              <div class="age-kicker" id="ageKicker">AGE</div>
              <div class="age-val" id="ageVal">Scan</div>
              <div class="age-tag" id="ageTag">—</div>
            </div>
            <div class="locboard" id="locBoard">
              <div class="age-kicker">OUTER LOCATION</div>
              <div class="age-val" id="locVal">Select</div>
              <div class="age-tag" id="locTag">—</div>
            </div>
          </div>
          <div class="identity" id="identity"><span class="empty">No container yet</span></div>
          <div class="split">
          <div class="ticket">
              <div class="lineswrap">
            <table>
              <thead><tr><th>Age</th><th>FcSku</th><th>Qty</th><th>Owner</th><th>Disposition</th></tr></thead>
                  <tbody id="lines"><tr><td colspan="5" class="empty">No lines</td></tr></tbody>
            </table>
              </div>
          </div>
          <div class="history">
              <div class="histhead">
                <span>HISTORY</span>
                <input id="filter" placeholder="Filter" />
              </div>
            <div class="histwrap">
              <table>
                  <thead><tr><th>Time</th><th>Container</th><th>Age</th><th>St</th></tr></thead>
                <tbody id="hist"></tbody>
              </table>
              </div>
            </div>
          </div>
          <div class="foot">
            <span id="footMsg">File saves on the first scan. Keep it closed in Excel.</span>
          </div>
        </div>
      </div>
      <div class="dbg" id="dbg">
        <div class="dbg-card">
          <div class="dbg-title">Debug</div>
          <ol class="howto">
            <li>Click Copy.</li>
            <li>Open the chat where you were asked for this.</li>
            <li>Click the message box.</li>
            <li>Press Ctrl+V to paste.</li>
            <li>Press Enter to send it.</li>
            <li>Click Close.</li>
            <li>Click the scan box and keep scanning.</li>
          </ol>
          <textarea id="dbgText" spellcheck="false"></textarea>
          <div class="dbg-actions">
            <button id="dbgCopy" type="button">Copy</button>
            <button id="dbgClose" type="button">Close</button>
          </div>
        </div>
      </div>
      <div class="sharebox" id="sharebox">
        <div class="sharebox-card">
          <div class="sharebox-title">Share the install link</div>
          <ol class="howto">
            <li>Click the black SHARE THE INSTALL LINK button.</li>
            <li>Open Chime or email.</li>
            <li>Click the message box. Press Ctrl+V. Send it.</li>
            <li>Tell them to open that link in Firefox.</li>
            <li>On the page that opens, they click Install.</li>
            <li>They click the Peculiar tab to come back.</li>
            <li>They press F5 to refresh. Then they can scan.</li>
          </ol>
          <div class="sharebox-url" id="shareUrl"></div>
          <div id="shareStatus"></div>
          <button id="shareGo" type="button">SHARE THE INSTALL LINK</button>
          <button id="shareClose" type="button">Close</button>
        </div>
      </div>
      <div class="excelock" id="excelock">
        <div class="excelock-card">
          <div class="excelock-title">Excel file is open</div>
          <div class="excelock-file" id="excelockFile"></div>
          <div class="excelock-msg" id="excelockMsg">Close that file in Excel, then press RETRY.</div>
          <ol class="howto">
            <li>Read the file name in the box above.</li>
            <li>Click Excel on the taskbar.</li>
            <li>Find that file. Click the X to close it.</li>
            <li>Come back to this Peculiar tab. Do not press F5.</li>
            <li>Click the black RETRY button.</li>
            <li>This box stays here until the save works.</li>
          </ol>
          <button id="excelockRetry" type="button">RETRY</button>
        </div>
      </div>
      <div class="accessdeny" id="accessdeny">
        <div class="accessdeny-card">
          <div class="accessdeny-stop">STOP</div>
          <div class="accessdeny-title" id="accessTitle">YOUR SCANS WERE NOT SAVED</div>
          <div class="accessdeny-file" id="accessFile"></div>
              <ol class="accessdeny-steps">
                <li>Click the yellow OPEN THE FOLDER button.</li>
                <li>A new tab opens. Wait.</li>
                <li>If Microsoft asks you to sign in, sign in with your Amazon account.</li>
                <li>Wait until the SharePoint folder finishes loading. You should see the files.</li>
                <li>Leave that tab open.</li>
                <li>Click the Peculiar tab at the top of Firefox to come back.</li>
                <li>Click the black RETRY button on this box.</li>
                <li>If it still says STOP, you need Can edit. Ask for that, then click RETRY again.</li>
              </ol>
          <div id="accessMsg">This box stays here until the save works. RETRY is the only way to close it.</div>
          <button id="accessOpen" type="button">OPEN THE FOLDER</button>
          <button id="accessRetry" type="button">RETRY</button>
        </div>
      </div>
      <div class="locprompt" id="locprompt">
        <div class="locprompt-card">
          <div class="locprompt-title">Select a location</div>
          <ol class="howto">
            <li>Click the location button for where you are.</li>
            <li>If it is not listed, click Other and type the name.</li>
            <li>The scan saves after you pick one.</li>
            <li>Click Cancel only if this scan should not be saved.</li>
          </ol>
          <div class="locprompt-for" id="locpromptFor"></div>
          <div class="locprompt-list" id="locpromptList"></div>
          <div class="locprompt-actions">
            <button id="locpromptOther" type="button">Other…</button>
            <button id="locpromptCancel" type="button">Cancel</button>
          </div>
        </div>
      </div>
      </div>
      <div class="dzpop" id="dzPrompt">
        <div class="dzpop-card">
          <div id="dzPromptText"></div>
          <div id="dzCheck">
            <div id="dzCheckText"></div>
            <a id="dzCheckBtn" href="${LOGIN_URL}" target="_blank" rel="noopener">Check</a>
          </div>
          <div class="dzpop-actions" id="dzPopActions">
            <button id="dzYes" type="button">Yes</button>
            <button id="dzNo" type="button">No</button>
          </div>
        </div>
      </div>
      <div class="plf-fab-dock"><button class="fab" id="fab">Line Flush</button></div>`;
    document.documentElement.append(hostEl);

    const input = shadow.getElementById("q");
    const note = shadow.getElementById("note");

    function isTextField(el) {
      return (
        el instanceof HTMLElement &&
        (el.tagName === "INPUT" || el.tagName === "TEXTAREA" || el.tagName === "SELECT" || el.isContentEditable)
      );
    }

    function anotherFieldHasFocus() {
      const inner = shadow.activeElement;
      if (inner instanceof HTMLElement && inner !== input && isTextField(inner)) return true;
      const outer = document.activeElement;
      if (!(outer instanceof HTMLElement)) return false;
      if (outer === hostEl || outer === document.body || outer === document.documentElement) return false;
      if (outer.id === "searchContainerInput" || outer.closest("#searchContainerButton")) return false;
      return isTextField(outer);
    }

    function focusScanBox() {
      if (!open || excelLockOpen || accessDeniedOpen || anotherFieldHasFocus()) return;
      if (shadow.getElementById("sharebox")?.classList.contains("open")) return;
      if (shadow.getElementById("dbg")?.classList.contains("open")) return;
      releasePageButton(document);
      if (shadow.activeElement === input) return;
      input.focus({ preventScroll: true });
    }
    restoreScanFocus = focusScanBox;
    const scanQueue = [];
    const heldSaves = [];
    let working = false;
    let excelLockOpen = false;
    let excelLockRetrying = false;
    let accessDeniedOpen = false;
    let open = !hostEl.classList.contains("closed");
    let toastedNotice = "";
    let toastedError = "";
    let alias = "";
    let spOk = false;
    let selectedId = "";

    function setBanner(kind, html) {
      note.className = "status " + (kind || "info");
      note.innerHTML = html;
    }

    function showExcelLock(fileName, stillOpen) {
      const file = fileName || sosCache.name || "today's workbook";
      hideAccessDenied();
      excelLockOpen = true;
      setOpen(true);
      shadow.getElementById("excelockFile").textContent = file;
      shadow.getElementById("excelockMsg").textContent = stillOpen
        ? "That file is still open in Excel. Close it, then press RETRY."
        : "Close that file in Excel, then press RETRY. This stays up until the save works.";
      shadow.getElementById("excelock").classList.add("open");
      const button = shadow.getElementById("excelockRetry");
      button.disabled = false;
      button.focus();
      setBanner("error", `<strong>Close Excel.</strong> ${escapeHtml(file)}`);
    }

    function showAccessDenied(stillBlocked) {
      const who = alias || sosCache.alias || "you";
      const file = sosCache.name || (who === "you" ? "today's workbook" : fileNameFor(who));
      accessDeniedOpen = true;
      hideExcelLock();
      setOpen(true);
      const signedOut = /\b401\b/.test(String(lastError || ""));
      shadow.getElementById("accessTitle").textContent = signedOut
        ? "SHAREPOINT IS NOT SIGNED IN"
        : stillBlocked
          ? "STILL BLOCKED. THE FILE WAS NOT CREATED."
          : heldSaves.length
            ? "YOUR SCANS WERE NOT SAVED"
            : "YOU CANNOT SAVE YET";
      shadow.getElementById("accessFile").textContent = `${who}  ·  ${file}`;
      shadow.getElementById("accessMsg").textContent = signedOut
        ? "Click the yellow button. Sign in if Microsoft asks. Wait for the folder. Come back here and press RETRY."
        : stillBlocked
          ? "SharePoint blocked you again. Click OPEN THE FOLDER, wait for that page to load, then press RETRY."
          : "SharePoint blocked you. No file was created. This box stays here until the save works. RETRY is the only way to close it.";
      shadow.getElementById("accessdeny").classList.add("open");
      const button = shadow.getElementById("accessRetry");
      button.disabled = false;
      shadow.getElementById("accessOpen").disabled = false;
      button.focus();
      setBanner("error", `<strong>STOP.</strong> Open the SharePoint folder, then press RETRY.`);
    }

    function hideAccessDenied() {
      accessDeniedOpen = false;
      shadow.getElementById("accessdeny").classList.remove("open");
      shadow.getElementById("accessRetry").disabled = false;
      shadow.getElementById("accessOpen").disabled = false;
    }

    function holdAccessDenied(err) {
      rememberHeldSave(err);
      showAccessDenied(accessDeniedOpen);
    }

    function hideExcelLock() {
      excelLockOpen = false;
      excelLockRetrying = false;
      shadow.getElementById("excelock").classList.remove("open");
      shadow.getElementById("excelockRetry").disabled = false;
    }

    function rememberHeldSave(err) {
      if (err?.record) {
        heldSaves.push({
          record: err.record,
          rows: [[err.record.container]],
          alias: err.alias,
          location: err.location || err.record.location,
        });
        return;
      }
      if (Array.isArray(err?.rows) && err.rows.length) {
        heldSaves.push({ rows: err.rows, alias: err.alias, location: err.location });
      }
    }

    function holdLockedSave(err) {
      rememberHeldSave(err);
      const already = excelLockOpen && shadow.getElementById("excelock").classList.contains("open");
      if (already) {
        setOpen(true);
        return;
      }
      showExcelLock(err?.fileName || sosCache.name, false);
    }

    async function retryFolderAccess() {
      const who = alias || (await currentAlias());
      alias = who;
      shadow.getElementById("opTitle").textContent = who;
      await assertSosFolder();
      await ensureSosCache(who);
      if (sosCache.book && sosCache.name) {
        await writeSosFile(sosCache.name, await workbookBytes(sosCache.book));
      }
      spOk = true;
      fileOk = true;
      lastError = "";
    }

    function retryHeldSaves() {
      if (excelLockRetrying) return;
      const jobs = heldSaves.splice(0, heldSaves.length);
      excelLockRetrying = true;
      shadow.getElementById("excelockRetry").disabled = true;
      shadow.getElementById("accessRetry").disabled = true;
      const finishFail = (err) => {
        excelLockRetrying = false;
        shadow.getElementById("excelockRetry").disabled = false;
        shadow.getElementById("accessRetry").disabled = false;
        if (err?.code === "ACCESS_DENIED" || isAccessDenied(0, err?.message)) {
          showAccessDenied(true);
          return;
        }
        if (err?.code === "FILE_LOCK") {
          showExcelLock(err.fileName || sosCache.name, true);
          return;
        }
        showExcelLock(err?.fileName || sosCache.name, true);
        shadow.getElementById("excelockMsg").textContent =
          `${err?.message || "Save failed."} Close the file, then press RETRY.`;
        shadow.getElementById("excelockRetry").focus();
      };
      const run = jobs.length
        ? enqueueSave(async () => {
            for (let i = 0; i < jobs.length; i++) {
              try {
                const record = jobs[i].record;
                if (!record) throw new Error("This scan could not be retried. Scan it again.");
                await appendSosRows(record, jobs[i].alias, jobs[i].location || record.location);
              } catch (err) {
                err.remaining = jobs.slice(i);
                throw err;
              }
            }
          })
        : retryFolderAccess();
      Promise.resolve(run)
        .then(() => {
          hideExcelLock();
          hideAccessDenied();
          excelLockRetrying = false;
          shadow.getElementById("excelockRetry").disabled = false;
          shadow.getElementById("accessRetry").disabled = false;
          fileOk = true;
          lastError = "";
          tick();
          if (!jobs.length) {
            setBanner("ready", `Saved. ${escapeHtml(sosCache.name || "The file")} is in the folder.`);
            focusScanBox();
            return;
          }
          const ids = [];
          for (const job of jobs) {
            for (const row of job.rows) {
              const id = cellText(row[0]);
              if (id && !ids.includes(id)) ids.push(id);
            }
          }
          setBanner("found", `<strong>SAVED</strong> ${ids.map((id) => escapeHtml(id)).join(", ")}`);
          focusScanBox();
        })
        .catch((err) => {
          const rest = Array.isArray(err?.remaining) ? err.remaining : jobs;
          if (rest.length) heldSaves.unshift(...rest);
          finishFail(err);
        });
    }

    function paintAge(result) {
      const board = shadow.getElementById("ageBoard");
      const kicker = shadow.getElementById("ageKicker");
      const val = shadow.getElementById("ageVal");
      const tag = shadow.getElementById("ageTag");
      const idle = { bg: "#ffffff", fg: "#111111", border: "#d8dee8" };
      const apply = (tone, kickerText, valueText, tagText) => {
        const ink = contrastInk(tone.bg);
        board.style.background = tone.bg;
        board.style.color = ink;
        board.style.borderColor = tone.border;
        kicker.style.color = ink;
        val.style.color = ink;
        tag.style.color = ink;
        kicker.textContent = kickerText;
        val.textContent = valueText;
        tag.textContent = tagText;
      };
      if (!result || (!result.oldestAge && result.ok !== true && !result.error)) {
        apply(idle, "AGE", result?.containerId || "Scan", "—");
        return;
      }
      if (result.error === "NOT_FOUND" || result.error === "NOT FOUND") {
        apply({ bg: "#e24b4b", border: "#b71c1c" }, "AGE", "No record", "ALERT");
        return;
      }
      if (result.ok === false && result.error) {
        apply({ bg: "#e6a23c", border: "#c4892c" }, "AGE", result.error, "ALERT");
        return;
      }
      const raw = cellText(result.oldestAge);
      const days = parseAgeDays(raw);
      const tone = ageTone(days);
      apply(tone, "AGE", raw || "n/a", tone.label);
    }

    function flashPanel() {
      const modal = shadow.getElementById("modal");
      const board = shadow.getElementById("ageBoard");
      const color = board && board.style.background;
      if (!modal || !color || color === "#ffffff") return;
      modal.style.setProperty("--plf-glow", color);
      modal.classList.remove("glow");
      void modal.offsetWidth;
      modal.classList.add("glow");
    }

    function clockNow() {
      const d = new Date();
      const p = (n) => String(n).padStart(2, "0");
      return `${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
    }

    function counts() {
      const ok = recent.filter((r) => r.status === "OK").length;
      const miss = recent.filter((r) => r.status === "NOT FOUND" || r.status === "NOT_FOUND").length;
      const err = recent.filter((r) => r.status !== "OK" && r.status !== "NOT FOUND" && r.status !== "NOT_FOUND").length;
      return { total: recent.length, ok, miss, err };
    }

    let shownOuterLocation = "";

    function paintLocationBoard() {
      const val = shadow.getElementById("locVal");
      const tag = shadow.getElementById("locTag");
      if (!val || !tag) return;
      val.textContent = shownOuterLocation || "—";
      tag.textContent = "";
    }

    function renderStats() {
      const c = counts();
      shadow.getElementById("counts").innerHTML =
        `<b>${c.total}</b> · <b class="st-ok">${c.ok}</b> ok · <b class="st-miss">${c.miss}</b> miss · <b class="st-err">${c.err}</b> err`;
      paintLocationBoard();
    }

    function showTicket(id, result) {
      const container = stripBracketText((result && result.containerId) || id);
      const units = cellText(result?.totalUnits);
      const cells = [
        container ? skuLink(container) : `<span class="empty">—</span>`,
        units ? escapeHtml(`${units} units`) : `<span class="empty">—</span>`,
      ];
      const identity = shadow.getElementById("identity");
      identity.style.gridTemplateColumns = "repeat(2, minmax(0, 1fr))";
      identity.innerHTML = cells.map((html) => `<div class="idcell">${html}</div>`).join("");
      shownOuterLocation = priorOuterLabel(outerLocationLabel(result), rememberedPrior(container));
      paintLocationBoard();
      paintAge(result);
      const lines = result?.inventory || [];
      shadow.getElementById("lines").innerHTML = lines.length
        ? lines
            .map((r) => {
              const sku = cellText(r.fcSku);
              let paint = "";
              if (sku) {
                const tone = /^unowned$/i.test(cellText(r.owner)) ? ageTone(99) : ageTone(parseAgeDays(r.age));
                if (tone.bg !== "#ffffff") paint = ` class="aged" style="--row:${tone.bg};--ink:${tone.fg}"`;
              }
              return `<tr${paint}><td>${dash(r.age)}</td><td>${skuLink(r.fcSku)}</td><td>${dash(r.quantity)}</td><td>${dash(r.owner)}</td><td>${dash(r.disposition)}</td></tr>`;
            })
            .join("")
        : `<tr><td colspan="5" class="empty">No inventory lines</td></tr>`;
    }

    function renderHistory() {
      const q = cellText(shadow.getElementById("filter").value).toLowerCase();
      const rows = recent
        .filter((r) => !q || `${r.id} ${r.sku} ${r.age}`.toLowerCase().includes(q))
        .slice(0, 60);
      shadow.getElementById("hist").innerHTML = rows.length
        ? rows
            .map((r) => {
              const st =
                r.status === "OK" ? "st-ok" : r.status === "NOT FOUND" || r.status === "NOT_FOUND" ? "st-miss" : "st-err";
              const active = r.id === selectedId ? "active" : "";
              const status = r.status === "OK" ? "OK" : r.status === "NOT FOUND" || r.status === "NOT_FOUND" ? "MISS" : "ERR";
              return `<tr class="${active}" data-id="${escapeHtml(r.id)}"><td>${escapeHtml((r.t || "").slice(11, 16))}</td><td>${escapeHtml(r.id)}</td><td>${escapeHtml(r.age || "")}</td><td class="${st}">${status}</td></tr>`;
            })
            .join("")
        : `<tr><td colspan="4" class="empty">No scans</td></tr>`;
    }

    function persist() {
      if (alias) saveHistory(alias, recent);
    }

    function tick() {
      shadow.getElementById("clock").textContent = clockNow();
      const pec = peculiarFresh();
      shadow.getElementById("lampPec").className = "lamp" + (pec ? " ok" : " bad");
      shadow.getElementById("lampSp").className = "lamp" + (spOk ? " ok" : " bad");
      const ses = GM_getValue(KEYS.session, null);
      const today = ses?.day === fileDate() && ses?.name;
      if (updateNotice && updateNoticeUntil && Date.now() > updateNoticeUntil) updateNotice = "";
      if (updateNotice && updateNotice !== toastedNotice) {
        toastedNotice = updateNotice;
        setBanner(/failed/i.test(updateNotice) ? "error" : "info", escapeHtml(updateNotice));
      }
      if (!updateNotice) toastedNotice = "";
      if (lastError && lastError !== toastedError) {
        toastedError = lastError;
        setBanner("error", `<strong>Save error.</strong> ${escapeHtml(lastError)}`);
      }
      if (!lastError) toastedError = "";
      if (today && fileOk) {
        const where = selectedLocation ? ` · ${escapeHtml(selectedLocation)}` : "";
        shadow.getElementById("footMsg").innerHTML =
          `<b>${escapeHtml(ses.name)}</b> · ${ses.count} containers${where}`;
      } else {
        shadow.getElementById("footMsg").textContent = "File saves on the first scan. Keep it closed in Excel.";
      }
      const outer = document.activeElement;
      focusNote =
        outer === hostEl
          ? `panel:${shadow.activeElement?.id || shadow.activeElement?.tagName || ""}`
          : `${outer?.id || outer?.tagName || ""}`;
      focusScanBox();
      maybePromptLocation();
    }

    function maybePromptLocation() {
      if (excelLockOpen || locationPromptOpen || working || !selectedLocation || !lastScanAt) return;
      if (Date.now() - lastScanAt < IDLE_LOCATION_MS) return;
      locationPromptOpen = true;
      const place = selectedLocation;
      const keep = window.confirm(`Continue with location ${place}?`);
      if (keep) {
        touchLocationClock();
      } else {
        selectedLocation = "";
        saveSelectedLocation();
        renderLocations();
        setBanner("info", "Select a location.");
      }
      locationPromptOpen = false;
    }

    function setOpen(on) {
      if (!on && (excelLockOpen || accessDeniedOpen)) return;
      open = on;
      hostEl.classList.toggle("closed", !on);
      hostEl.style.setProperty("background", on ? "#e7e9ee" : "transparent", "important");
      GM_setValue(KEYS.panelOpen, !!on);
      document.documentElement.style.overflow = "";
      if (on) setTimeout(focusScanBox, 50);
    }

    shadow.getElementById("close").addEventListener("click", () => setOpen(false));
    shadow.getElementById("fab").addEventListener("click", () => setOpen(true));
    const panelSize = shadow.getElementById("panelSize");
    panelSize.value = String(panelBoost());
    panelSize.addEventListener("change", () => {
      const next = Number(panelSize.value);
      GM_setValue(KEYS.panelSize, next === 1.25 || next === 1.5 ? next : 1);
      syncPanelScale();
      if (open) setTimeout(focusScanBox, 50);
    });
    const locationSelect = shadow.getElementById("location");
    const deleteLocationButton = shadow.getElementById("delLoc");

    function renderLocations() {
      const names = allLocations();
      locationSelect.innerHTML = [
        `<option value="">Select location</option>`,
        ...names.map((name) => `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`),
        `<option value="${OTHER_LOCATION}">Other…</option>`,
      ].join("");
      locationSelect.value = names.includes(selectedLocation) ? selectedLocation : "";
      if (locationSelect.value !== selectedLocation) selectedLocation = locationSelect.value;
      deleteLocationButton.disabled = !customLocations.includes(selectedLocation);
      paintLocationBoard();
    }

    customLocations = loadCustomLocations();
    selectedLocation = loadSelectedLocation();
    lastScanAt = Number(GM_getValue(KEYS.locationIdle, 0)) || 0;
    if (selectedLocation && !lastScanAt) touchLocationClock();
    renderLocations();
    document.addEventListener("visibilitychange", () => {
      if (!document.hidden) maybePromptLocation();
    });
    window.addEventListener("focus", () => maybePromptLocation());

    const pausedScans = [];

    function hideLocationPrompt() {
      locationPromptOpen = false;
      shadow.getElementById("locprompt").classList.remove("open");
    }

    function showLocationPrompt() {
      const list = shadow.getElementById("locpromptList");
      list.innerHTML = allLocations()
        .map((name) => `<button type="button" data-location="${escapeHtml(name)}">${escapeHtml(name)}</button>`)
        .join("");
      const waiting = pausedScans.map((id) => `<strong>${escapeHtml(id)}</strong>`).join(", ");
      shadow.getElementById("locpromptFor").innerHTML = waiting
        ? `Continue scan for ${waiting}`
        : "Choose where this scan belongs.";
      locationPromptOpen = true;
      shadow.getElementById("locprompt").classList.add("open");
    }

    function askLocationForScan(id) {
      const scanId = cellText(id);
      if (!scanId) return;
      if (!pausedScans.some((item) => idsMatch(item, scanId))) pausedScans.push(scanId);
      setBanner("info", `Select a location for <strong>${escapeHtml(scanId)}</strong>`);
      showLocationPrompt();
    }

    function releasePausedScans() {
      if (!selectedLocation || !pausedScans.length) return;
      const location = selectedLocation;
      const ids = pausedScans.splice(0);
      hideLocationPrompt();
      for (const scanId of ids) {
        if (scanQueue.some((job) => idsMatch(job.id, scanId))) continue;
        scanQueue.push({ id: scanId, location });
      }
      touchLocationClock();
      syncQueueLen();
      drainQueue();
      focusScanBox();
    }

    function cancelPausedScans() {
      const ids = pausedScans.splice(0);
      hideLocationPrompt();
      if (ids[0] && !input.value) input.value = ids[ids.length - 1];
      setBanner("info", "Select a location.");
      focusScanBox();
    }

    locationSelect.addEventListener("change", () => {
      const value = locationSelect.value;
      if (value === OTHER_LOCATION) {
        const entered = normalizeLocation(window.prompt("New location name") || "");
        if (!entered || entered.toLowerCase() === TOTAL_SHEET.toLowerCase()) {
          renderLocations();
          if (entered) setBanner("error", "TOTAL is reserved for the combined sheet.");
          return;
        }
        const existing = allLocations().find((name) => name.toLowerCase() === entered.toLowerCase());
        if (!existing) {
          customLocations = [...customLocations, entered];
          saveCustomLocations();
          selectedLocation = entered;
        } else {
          selectedLocation = existing;
        }
        saveSelectedLocation();
        touchLocationClock();
        renderLocations();
        setBanner("info", `Location <strong>${escapeHtml(selectedLocation)}</strong>`);
        releasePausedScans();
        input.focus();
        return;
      }
      selectedLocation = value;
      saveSelectedLocation();
      if (selectedLocation) touchLocationClock();
      deleteLocationButton.disabled = !customLocations.includes(selectedLocation);
      if (selectedLocation) {
        setBanner("info", `Location <strong>${escapeHtml(selectedLocation)}</strong>`);
        releasePausedScans();
      }
      input.focus();
    });

    deleteLocationButton.addEventListener("click", () => {
      if (!customLocations.includes(selectedLocation)) return;
      const removing = selectedLocation;
      if (!window.confirm(`Remove "${removing}" from the location list? Sheets already saved stay in the file.`)) return;
      customLocations = customLocations.filter((name) => name !== removing);
      saveCustomLocations();
      selectedLocation = "";
      saveSelectedLocation();
      renderLocations();
      setBanner("info", `Removed ${escapeHtml(removing)}`);
    });

    shadow.getElementById("locpromptList").addEventListener("click", (event) => {
      const button = event.target instanceof Element ? event.target.closest("[data-location]") : null;
      const name = button?.getAttribute("data-location") || "";
      if (!name) return;
      selectedLocation = name;
      saveSelectedLocation();
      touchLocationClock();
      renderLocations();
      setBanner("info", `Location <strong>${escapeHtml(selectedLocation)}</strong>`);
      releasePausedScans();
      input.focus();
    });

    shadow.getElementById("locpromptOther").addEventListener("click", () => {
      const entered = normalizeLocation(window.prompt("New location name") || "");
      if (!entered || entered.toLowerCase() === TOTAL_SHEET.toLowerCase()) {
        if (entered) setBanner("error", "TOTAL is reserved for the combined sheet.");
        return;
      }
      const existing = allLocations().find((name) => name.toLowerCase() === entered.toLowerCase());
      if (!existing) {
        customLocations = [...customLocations, entered];
        saveCustomLocations();
        selectedLocation = entered;
      } else {
        selectedLocation = existing;
      }
      saveSelectedLocation();
      touchLocationClock();
      renderLocations();
      setBanner("info", `Location <strong>${escapeHtml(selectedLocation)}</strong>`);
      releasePausedScans();
      input.focus();
    });

    shadow.getElementById("locpromptCancel").addEventListener("click", () => cancelPausedScans());

    shadow.getElementById("excelockRetry").addEventListener("click", () => retryHeldSaves());
    shadow.getElementById("accessRetry").addEventListener("click", () => retryHeldSaves());
    shadow.getElementById("accessOpen").addEventListener("click", () => {
      GM_openInTab(SHARE_FOLDER_URL, { active: true, insert: true });
    });
    const debugPanel = shadow.getElementById("dbg");
    const debugText = shadow.getElementById("dbgText");
    const sharePanel = shadow.getElementById("sharebox");
    const shareStatus = shadow.getElementById("shareStatus");
    shadow.getElementById("shareUrl").textContent = UPDATE_URL;

    function closeShare() {
      sharePanel.classList.remove("open");
      focusScanBox();
    }

    async function shareInstallLink() {
      let shared = false;
      try {
        if (navigator.share) {
          await navigator.share({
            title: SCRIPT_NAME,
            text: "Install Peculiar Line Flush in Tampermonkey.",
            url: UPDATE_URL,
          });
          shared = true;
        }
      } catch (err) {
        if (err && err.name === "AbortError") return;
      }
      let copied = false;
      try {
        GM_setClipboard(UPDATE_URL, "text");
        copied = true;
      } catch {
        copied = false;
      }
      if (shared) shareStatus.textContent = "Shared. Tell them: open it in Firefox, click Install, come back to Peculiar, then press F5.";
      else if (copied) shareStatus.textContent = "Copied. Now open Chime or email, click the message box, press Ctrl+V, and send it. Tell them to open it in Firefox, click Install, come back to Peculiar, and press F5.";
      else shareStatus.textContent = "Copy failed. Click the link above, press Ctrl+A, then press Ctrl+C. Then paste it in Chime.";
    }

    shadow.getElementById("share").addEventListener("click", () => {
      shareStatus.textContent = "";
      sharePanel.classList.add("open");
    });
    shadow.getElementById("shareGo").addEventListener("click", () => {
      shareInstallLink().catch(() => {
        shareStatus.textContent = "Copy failed. Click the link above, press Ctrl+A, then press Ctrl+C. Then paste it in Chime.";
      });
    });
    shadow.getElementById("shareClose").addEventListener("click", () => closeShare());

    function closeDebug() {
      debugPanel.classList.remove("open");
      focusScanBox();
    }

    async function openDebug() {
      let text = "";
      let copied = false;
      try {
        const result = await copyDebugText();
        text = result.text;
        copied = result.copied;
      } catch (err) {
        text = JSON.stringify({ version: VERSION, error: String(err?.message || err), focus: focusNote }, null, 2);
      }
      debugText.value = text;
      debugPanel.classList.add("open");
      debugText.focus();
      debugText.select();
      setBanner(
        copied ? "info" : "error",
        copied
          ? "<strong>Debug copied.</strong> Open the chat. Click the message box. Press Ctrl+V. Press Enter."
          : "<strong>Clipboard blocked.</strong> The text is selected. Press Ctrl+C. Then open the chat and press Ctrl+V."
      );
    }

    shadow.getElementById("debug").addEventListener("click", () => {
      openDebug().catch((err) => setBanner("error", escapeHtml(err.message || err)));
    });
    shadow.getElementById("dbgCopy").addEventListener("click", () => {
      const text = debugText.value;
      debugText.focus();
      debugText.select();
      let copied = false;
      try {
        GM_setClipboard(text, "text");
        copied = true;
      } catch {
        copied = false;
      }
      setBanner(
        copied ? "info" : "error",
        copied
          ? "<strong>Debug copied.</strong> Open the chat. Click the message box. Press Ctrl+V. Press Enter."
          : "<strong>Clipboard blocked.</strong> The text is selected. Press Ctrl+C. Then open the chat and press Ctrl+V."
      );
    });
    shadow.getElementById("dbgClose").addEventListener("click", () => closeDebug());
    shadow.getElementById("filter").addEventListener("input", renderHistory);
    shadow.getElementById("hist").addEventListener("click", (e) => {
      const tr = e.target.closest("tr[data-id]");
      if (!tr) return;
      selectedId = tr.getAttribute("data-id") || "";
      const hit = recent.find((r) => r.id === selectedId);
      if (hit?.result) showTicket(hit.id, hit.result);
      renderHistory();
    });

    function syncQueueLen() {
      scanQueueLen = scanQueue.length + (working ? 1 : 0);
    }

    function queueBanner(lookingId) {
      const n = scanQueue.length;
      const extra = n ? ` · ${n} queued` : "";
      if (lookingId) setBanner("info", `Looking up <strong>${escapeHtml(lookingId)}</strong>${extra}`);
    }

    function enqueueScan(raw) {
      const id = cellText(raw);
      if (!id) return;
      if (!selectedLocation) {
        askLocationForScan(id);
        return;
      }
      if (id.length < 4) {
        setBanner("error", "Container ID looks too short.");
        return;
      }
      if (working && idsMatch(selectedId, id)) return;
      if (scanQueue.some((job) => idsMatch(job.id, id))) return;
      touchLocationClock();
      scanQueue.push({ id, location: selectedLocation });
      syncQueueLen();
      if (working) queueBanner(selectedId);
      drainQueue();
    }

    async function drainQueue() {
      if (working) return;
      const job = scanQueue.shift();
      if (!job) {
        syncQueueLen();
        return;
      }
      working = true;
      syncQueueLen();
      try {
        await lookupOne(job.id, job.location);
      } finally {
        working = false;
        focusScanBox();
        syncQueueLen();
        if (scanQueue.length) drainQueue();
      }
    }

    async function lookupOne(id, location) {
      selectedId = id;
      showTicket(id, { containerId: id, inventory: [] });
      queueBanner(id);
      await new Promise((r) => requestAnimationFrame(() => r()));
      try {
        if (!isPeculiar && !peculiarFresh()) {
          GM_openInTab(PECULIAR_URL, false);
          const waitStart = Date.now();
          while (!peculiarFresh() && Date.now() - waitStart < 5000) await sleep(200);
        }
        if (!peculiarFresh()) throw new Error("Open Peculiar, finish Midway, leave that tab open.");
        const result = await lookup(id);
        if (result.ok) result.containerId = result.containerId || id;
        lastDebug = {
          t: nowIso(),
          containerId: id,
          ok: Boolean(result.ok),
          error: result.error || "",
          oldestAge: result.oldestAge || "",
          inventoryCount: (result.inventory || []).length,
          matched: idsMatch(result.containerId, id),
          lookupMs: result.lookupMs || 0,
          outerLocation: outerLocationLabel(result),
          raw: clip(result.raw || "", 600),
        };
        const who = alias || (await currentAlias());
        alias = who;
        const sku = result.inventory?.[0]?.fcSku || "";
        const status = result.ok ? "OK" : result.error === "NOT_FOUND" ? "NOT FOUND" : result.error || "ERROR";
        const stored = { ...result };
        delete stored.raw;
        selectedId = id;
        const scannedAt = nowIso();
        const prior = rememberedPrior(id);
        result.reportedOuter = priorOuterLabel(outerLocationLabel(result), prior);
        result.reportedParent = reportedParent(result.parentContainer, prior);
        const record = scanRecord(id, result, location, scannedAt);
        record.parent = result.reportedParent;
        record.outer = result.reportedOuter;
        recent.unshift({
          t: scannedAt,
          id,
          age: result.oldestAge || "",
          sku,
          status,
          location,
          record,
          result: stored,
        });
        persist();
        showTicket(id, result);
        maybeAskDropzone(id, result);
        flashPanel();
        renderStats();
        renderHistory();
        const extra = scanQueue.length ? ` · ${scanQueue.length} queued` : "";
        setBanner(
          result.ok ? "found" : result.error === "NOT_FOUND" ? "missing" : "error",
          result.ok
            ? `<strong>SAVING</strong> ${escapeHtml(id)} · ${escapeHtml(location)}${extra}`
            : `<strong>${result.error === "NOT_FOUND" ? "NO RECORD FOUND" : escapeHtml(status)}</strong> ${escapeHtml(id)} · ${escapeHtml(location)}${extra}`
        );
        enqueueSave(() => appendSosRows(record, who, location))
          .then((session) => {
            spOk = true;
            fileOk = true;
            lastError = "";
            tick();
            if (working || !idsMatch(selectedId, id)) return;
            const eolNote = session?.eolNote ? `<div>${escapeHtml(session.eolNote)}</div>` : "";
            setBanner(
              result.ok ? "found" : result.error === "NOT_FOUND" ? "missing" : "error",
              result.ok
                ? `<strong>SAVED</strong> ${escapeHtml(id)} · ${escapeHtml(location)}${eolNote}`
                : `<strong>${result.error === "NOT_FOUND" ? "NO RECORD FOUND" : escapeHtml(status)}</strong> · ${escapeHtml(session.name)}`
            );
          })
          .catch((err) => {
            fileOk = false;
            tick();
            if (err?.code === "FILE_LOCK") {
              holdLockedSave(err);
              return;
            }
            if (err?.code === "ACCESS_DENIED" || isAccessDenied(0, err?.message)) {
              if (!err.record) {
                err.record = record;
                err.rows = [[record.container]];
                err.alias = who;
                err.location = location;
              }
              holdAccessDenied(err);
              return;
            }
            if (working || !idsMatch(selectedId, id)) return;
            setBanner("error", `<strong>Lookup shown, save failed.</strong> ${escapeHtml(err.message || err)}`);
          });
      } catch (err) {
        lastDebug = { t: nowIso(), error: String(err.message || err) };
        setBanner(
          "error",
          `<strong>NOT SAVED.</strong> ${escapeHtml(err.message || err)} Open SOS folder once if this is a SharePoint login issue.`
        );
      }
    }

    function run() {
      const value = cellText(input.value);
      if (!value) return;
      if (value.length < 4) {
        setBanner("error", "Container ID looks too short.");
        return;
      }
      input.value = "";
      if (!selectedLocation) {
        askLocationForScan(value);
        return;
      }
      enqueueScan(value);
      focusScanBox();
    }

    input.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
      e.preventDefault();
        run();
      }
    });
    function takeScanKey(e) {
      e.preventDefault();
      e.stopPropagation();
      if (typeof e.stopImmediatePropagation === "function") e.stopImmediatePropagation();
    }

    function scanKeyChar(e) {
      if (e.key && e.key.length === 1) return e.key;
      const code = e.keyCode || e.which || 0;
      if (code >= 32 && code <= 126) return String.fromCharCode(code);
      return "";
    }

    onScanKey = (e) => {
      if (!open) return;
      if (excelLockOpen || accessDeniedOpen) {
        takeScanKey(e);
        if (e.key === "Enter") retryHeldSaves();
        return;
      }
      if (e.ctrlKey || e.metaKey || e.altKey) return;
      if (e.key === "Escape") {
        takeScanKey(e);
        if (shadow.getElementById("sharebox").classList.contains("open")) {
          shadow.getElementById("sharebox").classList.remove("open");
          focusScanBox();
          return;
        }
        if (debugPanel.classList.contains("open")) {
          closeDebug();
          return;
        }
        setOpen(false);
        return;
      }
      const path = typeof e.composedPath === "function" ? e.composedPath() : [];
      const filter = shadow.getElementById("filter");
      if (path.includes(input) || path.includes(filter) || anotherFieldHasFocus()) return;
      if (e.key === "Enter" || e.key === "Tab") {
        takeScanKey(e);
        run();
        return;
      }
      if (e.key === "Backspace") {
        takeScanKey(e);
        input.focus({ preventScroll: true });
        input.value = input.value.slice(0, -1);
        return;
      }
      const ch = scanKeyChar(e);
      if (!ch) return;
      takeScanKey(e);
      input.focus({ preventScroll: true });
      input.value += ch;
    };

    const dzAsk = shadow.getElementById("dzAsk");
    const dzStatus = shadow.getElementById("dzStatus");
    const dzPrompt = shadow.getElementById("dzPrompt");
    const dzPromptText = shadow.getElementById("dzPromptText");
    const dzPopActions = shadow.getElementById("dzPopActions");
    const dzCheck = shadow.getElementById("dzCheck");
    const dzCheckText = shadow.getElementById("dzCheckText");
    const dzCheckBtn = shadow.getElementById("dzCheckBtn");
    const dropPromptQueue = [];
    let dropPromptCurrent = null;
    let dropWaitingClose = false;
    let dropHold = null;
    let dropPhase = "";
    let dropSawTab = false;
    let dropCheckTimer = 0;
    let dropFailTimer = 0;
    let dropFailedId = "";
    dzAsk.checked = GM_getValue(KEYS.dropzoneAsk, false) === true;

    function paintDropzoneStatus(text) {
      if (dzStatus) dzStatus.textContent = text;
    }
    function paintAskState() {
      paintDropzoneStatus(dzAsk.checked ? `On · rcCRetStations asks for ${STATIONS_DROPZONE}` : "Off");
    }
    function moveTabOpen() {
      const heartbeat = Number(GM_getValue(KEYS.dropzoneHeartbeat, 0)) || 0;
      const hidden = Number(GM_getValue("plf.moveTabHidden", 0)) || 0;
      return moveTabStillOpen(heartbeat, hidden, Date.now(), HEARTBEAT_STALE_MS);
    }
    function hideMoveCheck() {
      dzCheck?.classList.remove("show");
      if (dzCheckText) dzCheckText.textContent = "";
      if (dzCheckBtn) dzCheckBtn.style.display = "";
    }
    function showMoveCheck() {
      if (!dzCheck || !dzCheckText) return;
      dzCheck.classList.add("show");
      if (dzCheckBtn) dzCheckBtn.style.display = "";
      dzCheckText.textContent = moveTabOpen()
        ? "Open Move App. There cannot be another tab open with the move tool. Close that tab, then click Check."
        : "Open Move App. There cannot be another tab open with the move tool.";
    }
    function beginDropScan() {
      if (dropPhase === "dropping" || !dropHold) return;
      if (moveTabOpen()) {
        dropPhase = "wait-close";
        return;
      }
      const offer = dropHold;
      dropPhase = "dropping";
      GM_setValue("plf.moveCheckHold", 0);
      const dropped = enqueueBackgroundDropzone(offer.container, offer.dropzone);
      if (dropped) {
        const checking = !moveCheckDone(GM_getValue(KEYS.moveChecks, null), Date.now());
        paintDropzoneStatus(checking ? `Check, then drop ${dropped.container}` : `Opening job 200 for ${dropped.container}`);
        ensureMoveTab();
      }
    }
    function hideDropPrompt() {
      dropPromptCurrent = null;
      dropWaitingClose = false;
      dropHold = null;
      dropPhase = "";
      dropSawTab = false;
      dropFailedId = "";
      clearTimeout(dropCheckTimer);
      clearTimeout(dropFailTimer);
      dzPrompt.classList.remove("open");
      dzPromptText.textContent = "";
      hideMoveCheck();
      if (dzPopActions) dzPopActions.style.display = "";
    }
    function showDropPrompt() {
      if (dropWaitingClose || dropPromptCurrent || !dropPromptQueue.length) {
        if (!dropPromptCurrent && !dropWaitingClose) hideDropPrompt();
        return;
      }
      dropPromptCurrent = dropPromptQueue.shift();
      const waiting = dropPromptQueue.length ? ` · ${dropPromptQueue.length} more` : "";
      dzPromptText.textContent = `Dropzone ${dropPromptCurrent.container} to ${dropPromptCurrent.dropzone}?${waiting}`;
      if (dzPopActions) dzPopActions.style.display = "";
      dzPrompt.classList.add("open");
    }
    function maybeAskDropzone(containerId, result) {
      const ask = dzAsk.checked === true;
      const outer = priorOuterLabel(outerLocationLabel(result), rememberedPrior(containerId));
      const offer = stationsDropPrompt(ask, outerLocationLabel(result), containerId);
      const blocked = offer ? dropAskBlocked(containerId, {
        holdContainer: dropHold?.container,
        currentContainer: dropPromptCurrent?.container,
        phase: dropPhase,
        waiting: dropWaitingClose,
      }) : false;
      rememberDropzone({
        container: cellText(containerId),
        outer,
        ask,
        dropzone: offer?.dropzone || "",
        step: blocked ? "in-flight" : offer ? "asked" : ask ? "skipped" : "off",
      });
      if (!offer || blocked) return;
      if (dropPhase === "failed") hideDropPrompt();
      const sameId = cellText(containerId).toLowerCase();
      for (let i = dropPromptQueue.length - 1; i >= 0; i--) {
        if (cellText(dropPromptQueue[i]?.container).toLowerCase() === sameId) dropPromptQueue.splice(i, 1);
      }
      forgetQueuedContainer(containerId);
      dropPromptQueue.push({ ...offer, outer: outerLocationLabel(result) });
      showDropPrompt();
    }
    function finishDropPrompt(accept) {
      const offer = dropPromptCurrent;
      if (!accept) {
        if (offer) {
          rememberDropzone({
            container: offer.container,
            outer: "rcCRetStations",
            ask: true,
            dropzone: offer.dropzone,
            step: "no",
          });
        }
        hideDropPrompt();
        showDropPrompt();
        return;
      }
      if (offer) {
        rememberPriorOuter(offer.container, offer.outer || "rcCRetStations");
        rememberDropzone({
          container: offer.container,
          outer: offer.outer || "rcCRetStations",
          ask: true,
          dropzone: offer.dropzone,
          step: "yes",
        });
        dropHold = { container: offer.container, dropzone: offer.dropzone, outer: offer.outer || "rcCRetStations" };
        dropPhase = "wait-check";
        dropSawTab = false;
        clearTimeout(dropCheckTimer);
        clearTimeout(dropFailTimer);
        dropCheckTimer = setTimeout(() => {
          if (!dropWaitingClose || dropPhase === "failed" || dropPhase === "") return;
          showMoveCheck();
        }, 3000);
        beginDropScan();
        const failThisDrop = () => {
          if (!dropWaitingClose || dropPhase === "failed" || dropPhase === "" || !dzPrompt.classList.contains("open")) return;
          const drive = Number(GM_getValue("plf.menuDrive", 0)) || 0;
          const checking = Boolean(drive) && Date.now() - drive < 90000;
          if (checking && Date.now() - drive < 45000) {
            clearTimeout(dropFailTimer);
            dropFailTimer = setTimeout(failThisDrop, dropFailWait(true, Date.now() - drive));
            return;
          }
          const container = cellText(dropHold?.container);
          const dropzone = cellText(dropHold?.dropzone);
          const reason = "The drop did not finish";
          dropPhase = "failed";
          dropFailedId = container.toLowerCase();
          dzPromptText.textContent = container ? `Not sent ${container}. ${reason}.` : reason;
          paintDropzoneStatus(container ? `Not sent ${container}: ${reason}` : reason);
          rememberDropzone({ container, dropzone, step: "not sent", error: reason });
          forgetQueuedContainer(container);
          hideMoveCheck();
        };
        clearTimeout(dropFailTimer);
        const driveNow = Number(GM_getValue("plf.menuDrive", 0)) || 0;
        const checkingNow = Boolean(driveNow) && Date.now() - driveNow < 90000;
        dropFailTimer = setTimeout(failThisDrop, dropFailWait(checkingNow, checkingNow ? Date.now() - driveNow : 0));
      }
      dropWaitingClose = true;
      dzPromptText.textContent = offer
        ? `Dropping ${offer.container} to ${offer.dropzone}`
        : "Dropping";
      if (dzPopActions) dzPopActions.style.display = "none";
      dzPrompt.classList.add("open");
    }
    function dropTabClosed() {
      if (dropPhase === "check-open" && dropSawTab) {
        beginDropScan();
        return;
      }
      if (dropPhase === "wait-close") {
        beginDropScan();
        return;
      }
      if (!dropWaitingClose || dropPhase !== "dropping") return;
      hideDropPrompt();
      showDropPrompt();
    }
    dzAsk.addEventListener("change", () => {
      GM_setValue(KEYS.dropzoneAsk, dzAsk.checked === true);
      if (!dzAsk.checked) {
        dropPromptQueue.splice(0, dropPromptQueue.length);
        hideDropPrompt();
      }
      paintAskState();
    });
    shadow.getElementById("dzYes").addEventListener("click", () => finishDropPrompt(true));
    shadow.getElementById("dzNo").addEventListener("click", () => finishDropPrompt(false));
    function armMoveCheck(e) {
      if (e) e.preventDefault();
      if (moveTabOpen()) {
        rememberDropzone({ step: "check-blocked", detail: "A Move App tab is still open" });
        paintDropzoneStatus("There cannot be another tab open with the move tool. Close it, then click Check.");
        if (dzCheckText && dzCheck?.classList.contains("show")) {
          dzCheckText.textContent = "There cannot be another tab open with the move tool. Close it, then click Check.";
        }
        return;
      }
      const now = Date.now();
      GM_setValue(KEYS.moveCheckAt, now);
      GM_setValue("plf.menuDrive", now);
      GM_setValue("plf.menu147Done", 0);
      GM_setValue("plf.menuReached", 0);
      GM_setValue("plf.menuHostAt", 0);
      GM_setValue("plf.itServiceAt", 0);
      GM_setValue("plf.moveCheckHold", now);
      GM_setValue("plf.scriptMoveOpen", { t: Date.now() });
      rememberDropzone({ step: "check-click", dropzone: LOGIN_URL });
      try {
        GM_openInTab(LOGIN_URL, { active: true, insert: true, setParent: true });
      } catch {
        /* The login tab could not be opened. */
      }
      paintDropzoneStatus("Move App is open. Close that tab. There cannot be another tab open with the move tool.");
      if (!dropHold || dropPhase === "dropping" || dropPhase === "failed") return;
      dropPhase = "check-open";
      dropSawTab = false;
      if (dzCheckText) dzCheckText.textContent = "Move App is open. Close that tab. There cannot be another tab open with the move tool. The drop starts after it closes.";
    }
    dzCheckBtn?.addEventListener("click", armMoveCheck);
    shadow.getElementById("moveCheck")?.addEventListener("click", armMoveCheck);
    setInterval(() => {
      if (dropPhase === "check-open" && moveTabOpen()) dropSawTab = true;
      if (dropPhase === "check-open" && dropSawTab && !moveTabOpen()) beginDropScan();
      if (dropPhase === "wait-close" && !moveTabOpen()) beginDropScan();
      if (dropPhase === "failed" && !moveTabOpen()) {
        hideDropPrompt();
        showDropPrompt();
      }
    }, 1000);
    GM_addValueChangeListener(KEYS.dropzoneHeartbeat, (_name, _old, value) => {
      if (Number(value) === 0) dropTabClosed();
    });
    GM_addValueChangeListener(KEYS.dropzoneStatus, (_name, _old, res) => {
      if (!res) return;
      if (dropFailedId && cellText(res.container).toLowerCase() === dropFailedId) return;
      rememberDropzone({
        container: cellText(res.container),
        dropzone: cellText(res.dropzone),
        step: res.ok ? "sent" : "not sent",
        error: cellText(res.error),
        detail: cellText(res.detail),
      });
      paintDropzoneStatus(
        res.ok
          ? `Sent ${res.container} → ${res.dropzone}`
          : `Not sent ${res.container}: ${res.error || "failed"}`
      );
      if (!res.ok) {
        if (dropPhase === "dropping") {
          dropPhase = "failed";
          dzPromptText.textContent = `Not sent ${cellText(res.container)}. ${cellText(res.error) || "The move did not finish."}`;
        }
        return;
      }
      const id = cellText(res.container).toLowerCase();
      const hit = recent.find((row) => cellText(row.id).toLowerCase() === id && row.record);
      if (hit) hit.record = { ...hit.record, dropped: "Dropped" };
      enqueueSave(() => markContainerDropped(res.container)).catch(() => {});
    });
    paintAskState();

    renderStats();
    tick();
    setOpen(true);
    setInterval(tick, 1000);
    setTimeout(focusScanBox, 200);

    currentAlias()
      .then(async (who) => {
        alias = who;
        shadow.getElementById("opTitle").textContent = who;
        const stored = loadHistory(who);
        if (stored.length) {
          recent.splice(0, recent.length, ...stored);
          renderStats();
          renderHistory();
          if (recent[0]?.result) showTicket(recent[0].id, recent[0].result);
        }
        await digest();
        await assertSosFolder();
        spOk = true;
        await ensureSosCache(who);
        fileOk = true;
        lastError = "";
        tick();
        setBanner("ready", "Ready");
      })
      .catch((err) => {
        spOk = false;
        fileOk = false;
        tick();
        if (err?.code === "ACCESS_DENIED" || isAccessDenied(0, err?.message)) {
          showAccessDenied(false);
          return;
        }
        setBanner(
          "error",
          `SharePoint save path failed. Open the Line Flush Records folder once, allow amazon-my.sharepoint.com, then refresh. ${escapeHtml(err.message || err)}`
        );
      });

    try {
      GM_registerMenuCommand("Open Line Flush Records", () => GM_openInTab(SHARE_FOLDER_URL, true));
      GM_registerMenuCommand("Open Peculiar", () => GM_openInTab(PECULIAR_URL, true));
      GM_registerMenuCommand("Copy Debug", () => copyDebugText().catch(() => {}));
    } catch {
      /* optional */
    }
  }

  const OTHER_SCAN_PANEL_IDS = [
    "tm-container-scan-panel",
    "tm-container-scan-panel-launcher",
    "tm-container-scan-panel-backdrop",
  ];

  function collectScanPanelElements() {
    const found = [];
    const seen = new Set();
    const add = (el) => {
      if (!(el instanceof Element) || seen.has(el)) return;
      if (el.id === "plf-scan-host" || el.id === "plf-old-script") return;
      seen.add(el);
      found.push(el);
    };
    for (const id of OTHER_SCAN_PANEL_IDS) add(document.getElementById(id));
    document.querySelectorAll("[id*='scan-panel'], [id*='ScanPanel'], [id*='scanpanel'], [data-role='scan-input'], .tm-title").forEach((el) => {
      const title = el.classList?.contains("tm-title") ? el.textContent || "" : "";
      const id = el.id || "";
      if (/scan-panel|scanpanel/i.test(id) || /scan panel/i.test(title) || el.getAttribute("data-role") === "scan-input") {
        add(el.closest("[id*='scan-panel'], [id*='ScanPanel'], [id*='scanpanel']") || el);
      }
    });
    return found;
  }

  function oldScriptLines() {
    const lines = [OLD_SCRIPT_NAME];
    const seen = new Set(lines.map((line) => line.toLowerCase()));
    const versions = new Set();
    for (const el of collectScanPanelElements()) {
      const title = (el.querySelector?.(".tm-title") || (el.classList?.contains("tm-title") ? el : null))?.textContent?.trim() || "";
      if (title && /scan panel/i.test(title) && !seen.has(title.toLowerCase())) {
        seen.add(title.toLowerCase());
        lines.push(title);
      }
      const version = el.getAttribute?.("data-version") || "";
      if (version) versions.add(version);
      const blob = `${el.id || ""} ${el.className || ""} ${el.getAttribute?.("title") || ""}`;
      const inline = blob.match(/\b\d+\.\d+\.\d+\b/);
      if (inline) versions.add(inline[0]);
    }
    if (versions.size) lines.push(`Version on this page: ${[...versions].join(", ")}`);
    else lines.push("Any version of this older scan panel");
    return lines;
  }

  function otherScanPanelOn() {
    return OTHER_SCAN_PANEL_IDS.some((id) => document.getElementById(id));
  }

  let lineFlushStarted = false;

  function startLineFlush() {
    if (otherScanPanelOn()) {
      showOldScriptWarning();
      return;
    }
    document.getElementById("plf-old-script")?.remove();
    if (!lineFlushStarted) {
      lineFlushStarted = true;
    startPeculiarWorker();
    }
    if (!document.getElementById("plf-scan-host")) startScanner();
  }

  function tryLineFlushAgain() {
    if (otherScanPanelOn()) {
      document.getElementById("plf-old-script")?.remove();
      showOldScriptWarning();
      return;
    }
    startLineFlush();
  }

  function showOldScriptWarning() {
    document.getElementById("plf-scan-host")?.remove();
    if (document.getElementById("plf-old-script")) return;
    const host = document.createElement("div");
    host.id = "plf-old-script";
    Object.assign(host.style, {
      position: "fixed",
      inset: "0",
      zIndex: "2147483647",
      display: "block",
      pointerEvents: "auto",
      overflow: "hidden",
    });
    paintPanelScale(host);
    const shadow = host.attachShadow({ mode: "open" });
    shadow.innerHTML = `
      <style>
        :host { all: initial; --plf-dpr: 1; --plf-vw: 100vw; --plf-vh: 100vh; }
        * { box-sizing: border-box; font-family: "Segoe UI", system-ui, sans-serif; }
        .plf-stage {
          position: absolute; left: var(--plf-place, 0px); top: var(--plf-place, 0px);
          width: var(--plf-vw); height: var(--plf-vh);
          transform: var(--plf-stage-transform, none);
          transform-origin: center center;
          pointer-events: auto;
        }
        .card {
          position: fixed; z-index: 1;
          left: 50%; top: 50%; transform: translate(-50%, -50%);
          width: min(760px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1)));
          max-height: calc((var(--plf-vh) - 24px) / var(--plf-boost, 1));
          overflow: auto;
          background: #ffffff; color: #111111;
          border: 3px solid #111111; border-radius: 14px;
          padding: 18px 18px 16px;
          display: flex; flex-direction: column; gap: 12px;
          box-shadow: 0 18px 50px rgba(0,0,0,.35);
        }
        .attn { font-size: 64px; font-weight: 900; letter-spacing: .08em; line-height: 1; text-align: center; background: #b42318; color: #ffffff; padding: 12px; }
        .lead { font-size: 28px; font-weight: 900; line-height: 1.2; margin: 0; text-align: center; }
        .box { border: 4px solid #111111; border-radius: 10px; padding: 12px; }
        .kicker { font-size: 16px; font-weight: 900; letter-spacing: .08em; }
        .name { font-size: 32px; font-weight: 900; line-height: 1.15; }
        .old { border-color: #b42318; background: #fdeceb; color: #b42318; }
        .steps { margin: 0; padding-left: 34px; }
        .steps li { margin: 10px 0; font-size: 24px; font-weight: 900; line-height: 1.25; }
        .try {
          height: 72px; border: 4px solid #111111; border-radius: 12px;
          background: #111111; color: #ffffff;
          font-size: 22px; font-weight: 900; letter-spacing: .02em;
          cursor: pointer;
        }
      </style>
      <div class="plf-stage">
        <div class="card">
          <div class="attn">STOP</div>
          <p class="lead">Turn the old script OFF before you scan.</p>
          <div class="box old">
            <div class="kicker">TURN THIS ONE OFF</div>
            <div class="name">${escapeHtml(OLD_SCRIPT_NAME)}</div>
            ${oldScriptLines().filter((line) => line.toLowerCase() !== OLD_SCRIPT_NAME.toLowerCase()).map((line) => `<div class="name">${escapeHtml(line)}</div>`).join("")}
          </div>
          <div class="box">
            <div class="kicker">LEAVE THIS ONE ON</div>
            <div class="name">${escapeHtml(SCRIPT_NAME)}</div>
            <div class="name">${escapeHtml(VERSION)}</div>
          </div>
          <ol class="steps">
            <li>Click the Tampermonkey icon. It is the puzzle piece at the top of Firefox.</li>
            <li>Find the red name above. Click its switch so it turns OFF.</li>
            <li>Leave Peculiar Line Flush ON.</li>
            <li>Click this Peculiar tab to come back.</li>
            <li>Click the black button below.</li>
            <li>If this box is still here, the old script is still on. Start again at step 1.</li>
          </ol>
          <button class="try" id="tryAgain" type="button">I TURNED THE OLD SCRIPT OFF</button>
        </div></div>`;
    shadow.getElementById("tryAgain").addEventListener("click", () => tryLineFlushAgain());
    document.documentElement.append(host);
  }

  function versionParts(value) {
    return String(value || "")
      .trim()
      .split(".")
      .map((part) => {
        const n = parseInt(part, 10);
        return Number.isFinite(n) ? n : 0;
      });
  }

  function versionIsNewer(remote, local) {
    const a = versionParts(remote);
    const b = versionParts(local);
    const n = Math.max(a.length, b.length);
    for (let i = 0; i < n; i++) {
      const diff = (a[i] || 0) - (b[i] || 0);
      if (diff > 0) return true;
      if (diff < 0) return false;
    }
    return false;
  }

  function versionInScript(text) {
    const head = String(text || "").slice(0, 4000);
    const match = head.match(/\/\/\s*@version\s+([0-9]+(?:\.[0-9]+){1,3})/);
    return match ? match[1] : "";
  }

  let updateCheckRunning = false;

  function showUpdateReady(remoteVersion) {
    const existing = document.getElementById("plf-update");
    if (existing?.dataset.remote === remoteVersion) return;
    existing?.remove();
    const host = document.createElement("div");
    host.id = "plf-update";
    host.dataset.remote = remoteVersion;
    host.style.setProperty("position", "fixed", "important");
    host.style.setProperty("inset", "0", "important");
    host.style.setProperty("z-index", "2147483647", "important");
    host.style.setProperty("display", "block", "important");
    host.style.setProperty("pointer-events", "auto", "important");
    host.style.setProperty("overflow", "hidden", "important");
    paintPanelScale(host);
    const shadow = host.attachShadow({ mode: "open" });
    shadow.innerHTML = `
      <style>
        :host { all: initial; --plf-dpr: 1; --plf-vw: 100vw; --plf-vh: 100vh; }
        * { box-sizing: border-box; font-family: "Segoe UI", system-ui, sans-serif; }
        .plf-stage {
          position: absolute; left: var(--plf-place, 0px); top: var(--plf-place, 0px);
          width: var(--plf-vw); height: var(--plf-vh);
          transform: var(--plf-stage-transform, none);
          transform-origin: center center;
          pointer-events: auto;
        }
        .card {
          position: fixed; z-index: 1;
          left: 50%; top: 50%; transform: translate(-50%, -50%);
          width: min(640px, calc((var(--plf-vw) - 24px) / var(--plf-boost, 1)));
          max-height: calc((var(--plf-vh) - 24px) / var(--plf-boost, 1));
          overflow: auto;
          background: #ffffff; color: #111111;
          border: 3px solid #111111; border-radius: 14px;
          padding: 18px 18px 16px;
          display: flex; flex-direction: column; gap: 12px;
          box-shadow: 0 18px 50px rgba(0,0,0,.35);
        }
        .attn { font-size: 28px; font-weight: 900; letter-spacing: .04em; }
        .lead { font-size: 16px; font-weight: 700; margin: 0; }
        .box { border: 2px solid #111111; border-radius: 10px; padding: 10px 12px; }
        .new { border-color: #0b6b2f; background: #e8f6ec; }
        .kicker { font-size: 12px; font-weight: 800; letter-spacing: .08em; }
        .name { font-size: 22px; font-weight: 900; line-height: 1.2; }
        .ver { font-size: 16px; font-weight: 800; }
        .steps { margin: 0; padding-left: 32px; }
        .steps li { margin: 8px 0; font-size: 22px; font-weight: 900; line-height: 1.3; }
        .go {
          height: 56px; border: 2px solid #111111; border-radius: 10px;
          background: #111111; color: #ffffff;
          font-size: 18px; font-weight: 900; cursor: pointer;
        }
      </style>
      <div class="plf-stage">
        <div class="card">
          <div class="attn">⚠️ NEW VERSION</div>
          <p class="lead">${escapeHtml(SCRIPT_NAME)} found a newer copy on its own.</p>
          <div class="box">
            <div class="kicker">ON THIS COMPUTER</div>
            <div class="name">${escapeHtml(VERSION)}</div>
          </div>
          <div class="box new">
            <div class="kicker">NEW COPY</div>
            <div class="name">${escapeHtml(remoteVersion)}</div>
          </div>
          <ol class="steps">
            <li>Click the black button at the bottom of this box.</li>
            <li>A new tab opens. That tab is Tampermonkey.</li>
            <li>On that tab, click Install.</li>
            <li>When it says the script was installed, close that tab.</li>
            <li>Click the Peculiar tab at the top of Firefox to come back.</li>
            <li>Press F5 to refresh this page.</li>
            <li>Wait until the page loads. Then scan again.</li>
          </ol>
          <button class="go" id="installUpdate" type="button">Install the new Peculiar Line Flush</button>
        </div></div>`;
    shadow.getElementById("installUpdate").addEventListener("click", () => {
      try {
        GM_openInTab(UPDATE_URL, { active: true, insert: true });
      } catch {
        window.open(UPDATE_URL, "_blank", "noopener");
      }
    });
    document.documentElement.append(host);
  }

  function noteUpdate(text, sticky) {
    updateNotice = text || "";
    updateNoticeUntil = !text || sticky ? 0 : Date.now() + 8000;
    const foot = document.getElementById("plf-scan-host")?.shadowRoot?.getElementById("footMsg");
    if (foot && updateNotice) foot.textContent = updateNotice;
  }

  async function readPublishedScript() {
    const url = `${UPDATE_URL}?plf=${Date.now()}`;
    let gmError = "";
    try {
      const res = await gmReq(url, { timeout: 15000, anonymous: true });
      if (res.status >= 200 && res.status < 300 && res.responseText) return res.responseText;
      gmError = `GitHub HTTP ${res.status || 0}`;
    } catch (err) {
      gmError = err.message || String(err);
    }
    try {
      const res = await fetch(url, { cache: "no-store", credentials: "omit" });
      if (res.ok) return await res.text();
      throw new Error(`GitHub HTTP ${res.status}`);
    } catch (err) {
      throw new Error(gmError || err.message || String(err));
    }
  }

  async function checkForScriptUpdate() {
    if (updateCheckRunning) return;
    updateCheckRunning = true;
    try {
      const text = await readPublishedScript();
      const remote = versionInScript(text);
      if (!remote || !versionIsNewer(remote, VERSION)) {
        document.getElementById("plf-update")?.remove();
        noteUpdate(`${SCRIPT_NAME} ${VERSION} is the newest version.`);
        return;
      }
      noteUpdate(`New version ${remote} is ready.`, true);
      showUpdateReady(remote);
    } catch (err) {
      noteUpdate(`Update check failed: ${err.message || err}`, true);
    } finally {
      updateCheckRunning = false;
    }
  }

  function frameShouldRun() {
    if (!isPeculiar) return false;
    if (isTop) return true;
    if (!document.querySelector("#searchContainerInput")) return false;
    try {
      if (pageWindow.top.document.querySelector("#searchContainerInput")) return false;
    } catch {
      return true;
    }
    return true;
  }

  function showBootError(message) {
    if (!document.documentElement) return;
    let el = document.getElementById("plf-boot-error");
    if (!el) {
      el = document.createElement("div");
      el.id = "plf-boot-error";
      el.style.setProperty("position", "fixed", "important");
      el.style.setProperty("inset", "0", "important");
      el.style.setProperty("z-index", "2147483647", "important");
      el.style.setProperty("overflow", "hidden", "important");
      el.style.setProperty("pointer-events", "none", "important");
      const shadow = el.attachShadow({ mode: "open" });
      shadow.innerHTML = `
        <style>
          :host { all: initial; --plf-dpr: 1; --plf-boost: 1; --plf-vw: 100vw; --plf-vh: 100vh; }
          .plf-boot-dock {
            position: absolute; left: 50%; bottom: 0; width: 0; height: 0;
            transform: var(--plf-scale, none);
            transform-origin: bottom center;
            pointer-events: none;
          }
          .card {
            position: absolute; left: 50%; bottom: 12px; transform: translateX(-50%);
            width: max-content;
            max-width: calc((var(--plf-vw) - 24px) / var(--plf-boost, 1));
            max-height: calc((var(--plf-vh) - 24px) / var(--plf-boost, 1));
            overflow: auto; pointer-events: auto;
            background: #ffffff; color: #111111;
            border: 3px solid #111111; border-radius: 12px;
            padding: 14px 16px;
            font: 800 18px/1.35 "Segoe UI", sans-serif;
            overflow-wrap: anywhere;
            box-shadow: 0 16px 40px rgba(0,0,0,.28);
          }
        </style>
        <div class="plf-boot-dock"><div class="card" id="msg"></div></div>`;
      document.documentElement.append(el);
    }
    paintPanelScale(el);
    el.shadowRoot.getElementById("msg").textContent = message;
  }

  function bootLineFlush() {
    try {
      if (!frameShouldRun()) return;
      document.getElementById("plf-boot-error")?.remove();
      if (otherScanPanelOn()) showOldScriptWarning();
      else if (!document.getElementById("plf-old-script")) startLineFlush();
    } catch (err) {
      showBootError(`${SCRIPT_NAME} did not start: ${err.message || err}`);
    }
  }

  function itServiceLoginLabel(text) {
    return cellText(text).replace(/\s+/g, " ").trim() === "IT Service Login";
  }

  function itServiceStillOnChooser(href) {
    return /idp-selection/i.test(String(href || ""));
  }

  function isMaaskLoginPage(href) {
    return /oidc\.prod\.na|maask\.amazonoperations\.com/i.test(String(href || ""));
  }

  function chooserHeldFromMaask() {
    const hold = Number(GM_getValue("plf.chooserHold", 0)) || 0;
    if (!hold) return false;
    GM_setValue("plf.chooserHold", 0);
    return true;
  }

  function leaveMaaskLogin() {
    if (!isTop || !isMaaskLoginPage(location.href)) return false;
    GM_setValue("plf.chooserHold", Date.now());
    rememberDropzone({ step: "maask-back", dropzone: LOGIN_URL, detail: location.hostname });
    try {
      location.replace(LOGIN_URL);
    } catch {
      location.href = LOGIN_URL;
    }
    return true;
  }

  function itServiceMenuWait() {
    return 1000;
  }

  function dropFailWait(checking, elapsedMs) {
    if (!checking) return 6000;
    const left = 45000 - Number(elapsedMs || 0);
    if (left <= 0) return 6000;
    return Math.max(2000, left);
  }

  function isMenuLauncherHref(href) {
    try {
      const parsed = new URL(String(href || ""));
      return /menu\.na\.aft\.amazonoperations\.app/i.test(parsed.hostname)
        && /^\/MEM3\/?$/i.test(parsed.pathname);
    } catch {
      return false;
    }
  }

  function followLoginToMenu(waitMs) {
    const drive = Number(GM_getValue("plf.menuDrive", 0)) || 0;
    if (!drive || Date.now() - drive > 90000) return;
    const due = Date.now() + Math.max(800, Number(waitMs) || 4000);
    if (followLoginToMenu.armed) {
      if (due < followLoginToMenu.due) followLoginToMenu.due = due;
      return;
    }
    followLoginToMenu.armed = true;
    followLoginToMenu.due = due;
    const timer = setInterval(() => {
      const reached = Number(GM_getValue("plf.menuReached", 0)) || 0;
      const currentDrive = Number(GM_getValue("plf.menuDrive", 0)) || 0;
      if (/menu\.na\.aft\.amazonoperations\.app/i.test(location.hostname)) {
        clearInterval(timer);
        return;
      }
      if (currentDrive && reached >= currentDrive) {
        clearInterval(timer);
        return;
      }
      if (Date.now() < followLoginToMenu.due) return;
      clearInterval(timer);
      if (followLoginToMenu.opened) return;
      followLoginToMenu.opened = true;
      rememberDropzone({ step: "menu-open", dropzone: MENU_URL, detail: "Login did not open the menu" });
      try {
        location.assign(MENU_URL);
      } catch {
        try { GM_openInTab(MENU_URL, { active: true, insert: true, setParent: true }); } catch { /* The menu tab could not be opened. */ }
      }
    }, 200);
  }

  function loginPress(el) {
    if (!el) return;
    const view = el.ownerDocument?.defaultView || pageWindow;
    const opts = { bubbles: true, cancelable: true, composed: true, view };
    ["pointerdown", "mousedown", "pointerup", "mouseup", "click"].forEach((type) => {
      try {
        const Ctor = type.startsWith("pointer") && view.PointerEvent ? view.PointerEvent : view.MouseEvent;
        el.dispatchEvent(new Ctor(type, opts));
      } catch {
        /* This page does not accept that pointer event. */
      }
    });
    try { el.focus(); } catch { /* The login button kept focus. */ }
    try { el.click(); } catch { /* The login button kept its click. */ }
  }

  function itServiceControl() {
    let found = null;
    const consider = (el) => {
      if (found || !el) return;
      const label = (el.innerText || el.textContent || "").replace(/\s+/g, " ").trim();
      if (!itServiceLoginLabel(label)) return;
      const button = el.closest("alchemy-button, button, a, [role='button']") || el;
      const buttonLabel = (button.innerText || button.textContent || "").replace(/\s+/g, " ").trim();
      if (!itServiceLoginLabel(buttonLabel) || /MAASK/i.test(buttonLabel)) return;
      const inner = button.shadowRoot && button.shadowRoot.querySelector("button, a, [role='button']");
      found = { host: button, inner: inner || null, label: el };
    };
    const walk = (root) => {
      if (!root || !root.querySelectorAll || found) return;
      root.querySelectorAll("alchemy-button, button, a, [role='button'], span.button__label").forEach((node) => {
        consider(node);
        if (node.shadowRoot) walk(node.shadowRoot);
      });
    };
    walk(document);
    return found;
  }

  function pressItServiceLogin() {
    if (!itServiceStillOnChooser(location.href)) return false;
    const control = itServiceControl();
    if (!control) return false;
    const now = Date.now();
    const ready = Boolean(control.inner);
    if (ready && pressItServiceLogin.innerAt && now - pressItServiceLogin.innerAt < 800) return true;
    loginPress(ready ? control.inner : control.label);
    loginPress(control.host);
    if (!pressItServiceLogin.logged) {
      pressItServiceLogin.logged = true;
      GM_setValue("plf.itServiceAt", now);
      rememberDropzone({ step: "it-service", dropzone: location.href, detail: "IT Service Login" });
    }
    if (ready) pressItServiceLogin.innerAt = now;
    followLoginToMenu(itServiceMenuWait());
    return ready;
  }

  function watchItServiceLogin() {
    if (!isLoginChooser) return;
    const onChooser = itServiceStillOnChooser(location.href);
    if (onChooser && chooserHeldFromMaask()) return;
    if (!onChooser) {
      if (Number(GM_getValue("plf.itServiceAt", 0)) > 0) followLoginToMenu(itServiceMenuWait());
      return;
    }
    const seen = new Set();
    const tryClick = () => {
      try {
        pressItServiceLogin();
      } catch {
        /* The login page changed shape. */
      }
      const watch = (root) => {
        if (!root || seen.has(root) || !root.querySelectorAll) return;
        seen.add(root);
        try {
          const obs = new MutationObserver(tryClick);
          obs.observe(root, { childList: true, subtree: true });
          setTimeout(() => obs.disconnect(), 20000);
        } catch {
          /* This root cannot be watched. */
        }
        root.querySelectorAll("*").forEach((node) => {
          if (node.shadowRoot) watch(node.shadowRoot);
        });
      };
      if (document.documentElement) watch(document.documentElement);
    };
    tryClick();
    const timer = setInterval(() => {
      if (!itServiceStillOnChooser(location.href)) {
        clearInterval(timer);
        return;
      }
      tryClick();
    }, 200);
    setTimeout(() => clearInterval(timer), 20000);
    if (!document.documentElement) document.addEventListener("DOMContentLoaded", tryClick, { once: true });
  }
  if (!leaveMaaskLogin()) watchItServiceLogin();
  if (isTop && (isMoveApp || isAftMenu || isFcMenu || isLoginChooser)) scriptMoveTabOwned();

  if (isPeculiar) {
    let armed = false;
    const tryBoot = () => {
      if (!document.documentElement) return;
      if (!frameShouldRun()) return;
      if (!armed) {
        armed = true;
        watchPanelScale();
        checkForScriptUpdate();
        setInterval(checkForScriptUpdate, 2 * 60 * 1000);
        document.addEventListener("visibilitychange", () => {
          if (document.visibilityState === "visible") {
            bootLineFlush();
            checkForScriptUpdate();
          }
        });
      }
      bootLineFlush();
    };
    tryBoot();
    [400, 1200, 3000, 6000].forEach((ms) => setTimeout(tryBoot, ms));
    setInterval(tryBoot, 2000);
  }

  if (isMoveApp && isTop) {
    const bootMove = () => {
      if (!document.documentElement) return;
      if (onJob200() && !/404|not found/i.test(document.title)) {
        startMoveDropzoneWorker();
        return;
      }
      const started = Number(GM_getValue("plf.menuDrive", 0)) || 0;
      const driving = started > 0 && Date.now() - started < 2 * 60 * 1000;
      const holding = Number(GM_getValue("plf.moveCheckHold", 0)) > 0;
      const pack = GM_getValue(KEYS.dropzoneQueue, null);
      const cursor = Number(GM_getValue(KEYS.dropzoneCursor, 0)) || 0;
      const pending = (Array.isArray(pack?.jobs) ? pack.jobs : []).some((job) => job && Number(job.n) > cursor);
      const menu = onMoveMenu() || Boolean(document.getElementById("menu-entry-text-2") || document.getElementById("menu-entry-move-2"));
      if ((!driving && !holding && !pending) || !menu) return;
      if (clickIndividualMove()) return;
      if (driving && !bootMove.typed && document.body && Date.now() - started > 400) {
        bootMove.typed = true;
        const target = document.body;
        try { target.focus(); } catch { /* The menu kept focus. */ }
        fireMoveKey(target, "2");
        fireMoveKey(target, "Enter");
        rememberDropzone({ step: "individual-2", dropzone: "2" });
      }
    };
    bootMove();
    [400, 1200, 3000].forEach((ms) => setTimeout(bootMove, ms));
  }

  function launcherField() {
    return document.getElementById("qlInput");
  }

  function calmCodeField() {
    return document.getElementById("calmCode") || document.querySelector("[name='calmCode']");
  }

  function visibleMenuField() {
    let best = null;
    let area = 0;
    document.querySelectorAll("input, textarea").forEach((el) => {
      if (el.disabled || el.id === "calmCode" || el.getAttribute("name") === "calmCode") return;
      const type = String(el.getAttribute("type") || "text").toLowerCase();
      if (["hidden", "password", "checkbox", "radio", "submit", "button", "file", "image"].includes(type)) return;
      const rect = el.getBoundingClientRect?.();
      const box = (rect?.width || 0) * (rect?.height || 0);
      if (box > area && rect.width >= 40 && rect.height >= 12) {
        area = box;
        best = el;
      }
    });
    return best;
  }

  function menuFormFor(field) {
    if (field?.form) return field.form;
    const calm = calmCodeField();
    if (calm?.form) return calm.form;
    return document.forms?.[0] || null;
  }

  function menuSnapshot(field, extra) {
    const rect = field?.getBoundingClientRect?.();
    const type = field ? String(field.getAttribute?.("type") || "") : "";
    let style = null;
    try { style = field ? getComputedStyle(field) : null; } catch { style = null; }
    const hidden = !field
      || type === "hidden"
      || style?.display === "none"
      || style?.visibility === "hidden"
      || Number(style?.opacity) === 0
      || ((rect?.width || 0) < 2 && (rect?.height || 0) < 2);
    const form = menuFormFor(field);
    const inputs = Array.from(document.querySelectorAll("input, textarea")).slice(0, 8).map((el) => {
      const box = el.getBoundingClientRect?.();
      return {
        id: el.id || "",
        name: el.getAttribute("name") || "",
        type: el.getAttribute("type") || "",
        value: cellText(el.value).slice(0, 24),
        w: Math.round(box?.width || 0),
        h: Math.round(box?.height || 0),
      };
    });
    const frames = Array.from(document.querySelectorAll("iframe, frame")).slice(0, 4).map((frame) => ({
      id: frame.id || "",
      src: cellText(frame.getAttribute("src") || frame.src).slice(0, 180),
    }));
    const active = document.activeElement;
    const screen = cellText(document.body?.innerText).slice(0, 500);
    const visible = visibleMenuField();
    return {
      t: nowIso(),
      href: location.href,
      title: document.title || "",
      ready: document.readyState,
      active: active ? `${active.tagName}#${active.id || ""}` : "",
      field: field ? {
        id: field.id || "",
        name: field.getAttribute?.("name") || "",
        type,
        value: cellText(field.value ?? field.textContent).slice(0, 24),
        hidden: Boolean(hidden),
        w: Math.round(rect?.width || 0),
        h: Math.round(rect?.height || 0),
        html: cellText(field.outerHTML).slice(0, 240),
      } : null,
      visible: visible ? {
        id: visible.id || "",
        name: visible.getAttribute("name") || "",
        value: cellText(visible.value).slice(0, 24),
      } : null,
      form: form ? {
        action: cellText(form.getAttribute("action") || form.action).slice(0, 180),
        method: String(form.method || "").toLowerCase(),
        names: Array.from(form.elements || []).slice(0, 8).map((el) => el.name || el.id || el.tagName),
      } : null,
      inputs,
      frames,
      screen,
      screenHas147: screen.includes("147"),
      ...extra,
    };
  }

  function saveMenuShot(shot) {
    GM_setValue("plf.menuShot", shot);
  }

  function continueSessionPrompt(text) {
    const line = cellText(text).replace(/\s+/g, " ");
    return /do you want to continue your .+ session while using this app\?/i.test(line);
  }

  function continueSessionYes(links) {
    const rows = Array.isArray(links) ? links : [];
    return rows.find((link) => /^yes$/i.test(cellText(link?.text)) && /\/continue\//i.test(cellText(link?.href))) || null;
  }

  function continueSessionTarget(href, base) {
    const raw = cellText(href);
    if (!/\/continue\//i.test(raw)) return "";
    try {
      return new URL(raw, base || "https://menu.na.aft.amazonoperations.app/").href;
    } catch {
      return "";
    }
  }

  function onContinueSessionPage() {
    if (/confirmSessionKill/i.test(location.pathname)) return true;
    const message = document.querySelector("#endSessionMessage");
    return continueSessionPrompt(message?.textContent || "");
  }

  function clickContinueSession() {
    if (clickContinueSession.done || !onContinueSessionPage()) return false;
    const message = document.querySelector("#endSessionMessage > p") || document.querySelector("#endSessionMessage p") || document.querySelector("#endSessionMessage");
    const links = Array.from(document.querySelectorAll("a")).map((el) => ({
      text: el.textContent,
      href: el.getAttribute("href") || el.href || "",
      el,
    }));
    const yes = continueSessionYes(links);
    const next = continueSessionTarget(yes?.el?.href || yes?.href, location.href);
    if (!yes?.el || !next || next === location.href) return false;
    rememberDropzone({
      step: "continue-session",
      dropzone: next,
      detail: cellText(message?.textContent).slice(0, 180),
    });
    GM_setValue(KEYS.dropzoneHeartbeat, Date.now());
    try { yes.el.click(); } catch { /* The Yes link did not take the click. */ }
    try {
      location.assign(next);
      clickContinueSession.done = true;
    } catch {
      return false;
    }
    return true;
  }

  async function typeMenuCode() {
    if (onContinueSessionPage()) {
      clickContinueSession();
      return;
    }
    const started = Number(GM_getValue("plf.menuDrive", 0)) || 0;
    if (!started || Date.now() - started > 90000 || typeMenuCode.drive === started || typeMenuCode.running) return;
    if (Number(GM_getValue("plf.menu147Done", 0)) === started) return;
    typeMenuCode.running = true;
    let field = null;
    try {
    const deadline = Date.now() + 8000;
    let launcher = null;
    while (!launcher && Date.now() < deadline && Date.now() - started < 90000) {
      GM_setValue(KEYS.dropzoneHeartbeat, Date.now());
      launcher = launcherField() || visibleMenuField();
      if (!launcher) await sleep(150);
    }
    if (!launcher) return;
    typeMenuCode.drive = started;
    field = launcher;
    const before = menuSnapshot(field, { step: "seen", keys: "" });
    saveMenuShot(before);
    rememberDropzone({
      step: "menu-field",
      dropzone: location.href,
      detail: `${field?.id || field?.getAttribute?.("name") || "none"} value=${before.field?.value || "empty"}`,
    });
    if (!field) return;
    try { field.focus(); } catch { /* The QuickLauncher kept focus. */ }
    let built = "";
    for (const ch of ["1", "4", "7"]) {
      built += ch;
      if ("value" in field) moveSetField(field, built);
      fireMoveKey(field, ch);
      GM_setValue(KEYS.dropzoneHeartbeat, Date.now());
      await sleep(70);
    }
    if ("value" in field && cellText(field.value) !== "147") moveSetField(field, "147");
    fireMoveKey(field, "Enter");
    GM_setValue("plf.menu147Done", started);
    const form = field.form || menuFormFor(field);
    const submit = form ? "form.submit" : "enter";
    const after = menuSnapshot(field, { step: "submit", keys: "147 Enter", submit, typedInto: field.id || field.getAttribute?.("name") || field.tagName });
    saveMenuShot(after);
    rememberDropzone({
      step: "menu-147",
      dropzone: location.href,
      detail: `${after.typedInto} value=${after.field?.value || "empty"} screen147=${after.screenHas147} ${submit}`,
      error: cellText(field.value) === "147" || after.screenHas147 ? "" : "147 was not in the QuickLauncher",
    });
    if (!form || form === calmCodeField()?.form) return;
    try { form.submit(); } catch { /* Enter already submitted the QuickLauncher. */ }
    } finally {
      typeMenuCode.running = false;
    }
  }

  if ((isMoveApp || isAftMenu || isFcMenu) && isTop) {
    window.addEventListener("pagehide", () => {
      GM_setValue("plf.moveTabHidden", Date.now());
    });
  }

  function noteMenuLauncher() {
    const started = Number(GM_getValue("plf.menuDrive", 0)) || 0;
    if (!started || Date.now() - started > 90000) return;
    if (Number(GM_getValue("plf.menu147Done", 0)) === started) return;
    if (onContinueSessionPage()) return;
    const launcher = Boolean(document.getElementById("qlInput")) || isMenuLauncherHref(location.href);
    if (launcher) {
      GM_setValue("plf.menuReached", Date.now());
      return;
    }
    if (!/menu\.na\.aft\.amazonoperations\.app/i.test(location.hostname)) return;
    const landed = Number(GM_getValue("plf.menuHostAt", 0)) || 0;
    if (!landed) {
      GM_setValue("plf.menuHostAt", Date.now());
      return;
    }
    if (Date.now() - landed < 800 || noteMenuLauncher.opened) return;
    noteMenuLauncher.opened = true;
    rememberDropzone({ step: "menu-open", dropzone: MENU_URL, detail: "Login did not open MEM3" });
    try { location.assign(MENU_URL); } catch { /* The menu page stayed where it was. */ }
  }

  if (isAftMenu || isFcMenu) {
    if (isAftMenu && isTop) noteMenuLauncher();
    typeMenuCode();
    setInterval(() => {
      if (isAftMenu && isTop) noteMenuLauncher();
      typeMenuCode();
    }, 700);
  }

  if (isAftMenu && isTop) {
    const watchStarted = Date.now();
    const watchContinue = () => clickContinueSession();
    watchContinue();
    const watchTimer = setInterval(() => {
      if (clickContinueSession()) {
        clearInterval(watchTimer);
        return;
      }
      if (!onContinueSessionPage() && document.readyState === "complete" && Date.now() - watchStarted > 1500) {
        clearInterval(watchTimer);
      }
    }, 300);
    setTimeout(() => clearInterval(watchTimer), 20000);
  }

  if (isFcMenu && isTop) {
    const showFcMenu = (text) => {
      const paint = () => {
        if (!document.documentElement) return;
        let el = document.getElementById("plf-move-badge");
        if (!el) {
          el = document.createElement("div");
          el.id = "plf-move-badge";
          el.style.cssText = "position:fixed;left:8px;bottom:8px;z-index:2147483647;background:#111111;color:#ffffff;font:700 14px Segoe UI,sans-serif;padding:8px 10px;border-radius:8px;max-width:420px;";
          document.documentElement.appendChild(el);
        }
        el.textContent = text;
      };
      paint();
      document.addEventListener("DOMContentLoaded", paint);
    };
    const note = () => {
      noteMoveLanded();
      GM_setValue(KEYS.dropzoneHeartbeat, Date.now());
    };
    note();
    rememberDropzone({ step: "fcmenu", dropzone: location.href });
    showFcMenu("This is FC Menu.");
    setInterval(note, 4000);
  }
})();
