#!/usr/bin/env node
/**
 * GitHub Actions Auto-Sync: Google Drive (Folder BEKASI BARU) -> data/{sa,pv,mf,manifest}.json
 *
 * Mendukung 3 mode sumber otomatis (tanpa perlu update Code.gs):
 *   1) Service Account (jika secret GDRIVE_SERVICE_ACCOUNT_JSON diset — folder boleh Private)
 *   2) Google Drive API Key (jika secret GOOGLE_DRIVE_API_KEY diset — folder Viewer)
 *   3) Public Folder Auto-Scan + Direct File IDs (tanpa secret apa pun! Cukup folder diset
 *      "Anyone with the link: Viewer" — scan otomatis embeddedfolderview + fallback SA/PV/MF File IDs)
 *   4) Optional: DRIVE_APPS_SCRIPT_URL secret jika ingin menarik via Web App /exec
 *
 * Parsing 100% menggunakan engine parser asli dari index.html agar angka dijamin identik.
 */

import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import crypto from "node:crypto";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const ROOT = path.resolve(path.dirname(new URL(import.meta.url).pathname), "..");
const INDEX_PATH = path.join(ROOT, "index.html");
const DATA_DIR = path.join(ROOT, "data");

const FOLDER_ID = (process.env.DRIVE_FOLDER_ID || "1nE9FB3VIGKuNMwGh5D0QVKHfMbEejxqS").trim();
const EXPLICIT_IDS = {
  SA: (process.env.SA_FILE_ID || "").trim(),
  PV: (process.env.PV_FILE_ID || "1CoSnVBlkmBXfiGd0BJjuE4A-L_oIoGEV").trim(),
  MF: (process.env.MF_FILE_ID || "").trim(),
  CVM: (process.env.CVM_FILE_ID || "1d_gBU5OT1g3eLu-U-cE87UY2O_rsLfra").trim()
};

/* ============================================================================
   HELPERS: FILENAME CLASSIFICATION & FORMATTING
   ============================================================================ */
function normName(s) {
  return String(s || "")
    .toUpperCase()
    .replace(/\.XLSX?$/i, "")
    .replace(/[&_\-\.\(\)\[\]]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function classifyFile(name) {
  const up = String(name || "").toUpperCase();
  const norm = normName(name);
  if (norm.includes("TRACKING CVM") || /(^|[\s_\-\.\(\[])CVM([\s_\-\.\)\]]|$)/.test(up)) return "CVM";
  if (norm.includes("MANFEE") || norm.includes("MANAGEMENT FEE") || norm.includes("REPORT ST")) return "MF";
  if (/(^|[\s_\-\.\(\[])PV([\s_\-\.\)\]]|$)/.test(up) || norm.includes("SALES PLAN PV")) return "PV";
  if (/(^|[\s_\-\.\(\[])SA([\s_\-\.\)\]]|$)/.test(up) || norm.includes("SALES PLAN SA")) return "SA";
  return "";
}

function formatWib(date = new Date()) {
  try {
    return new Intl.DateTimeFormat("id-ID", {
      timeZone: "Asia/Jakarta",
      day: "2-digit",
      month: "short",
      year: "numeric",
      hour: "2-digit",
      minute: "2-digit",
      hour12: false
    }).format(date) + " WIB";
  } catch {
    return date.toISOString();
  }
}

function isValidZipOrXls(buf) {
  if (!buf || buf.length < 100) return false;
  // ZIP (.xlsx): PK\x03\x04 | Legacy OLE (.xls): D0 CF 11 E0
  const isZip = buf[0] === 0x50 && buf[1] === 0x4b && buf[2] === 0x03 && buf[3] === 0x04;
  const isOle = buf[0] === 0xd0 && buf[1] === 0xcf && buf[2] === 0x11 && buf[3] === 0xe0;
  return isZip || isOle;
}

function sha256Short(str) {
  return crypto.createHash("sha256").update(str).digest("hex").slice(0, 12);
}

/* ============================================================================
   LOAD EXACT PARSER ENGINE FROM index.html
   ============================================================================ */
function loadIndexParserEngine() {
  let XLSX;
  try {
    XLSX = require("xlsx");
  } catch (e) {
    throw new Error("Package 'xlsx' belum terpasang. Jalankan: npm install --no-save xlsx@0.18.5");
  }

  const html = fs.readFileSync(INDEX_PATH, "utf8");
  const scripts = [...html.matchAll(/<script(?:\s[^>]*)?>([\s\S]*?)<\/script>/gi)]
    .map(m => m[1])
    .filter(s => s.trim().length > 0);
  const mainScript = scripts[scripts.length - 1];

  const elements = new Map();
  const makeEl = id => {
    const attrs = new Map();
    const el = {
      id, innerHTML: "", textContent: "", value: "", checked: false, disabled: false,
      style: { setProperty() {}, removeProperty() {}, getPropertyValue() { return ""; } },
      dataset: {}, className: "", children: [],
      classList: { add() {}, remove() {}, toggle() {}, contains() { return false; } },
      setAttribute(k, v) { attrs.set(String(k), String(v)); },
      getAttribute(k) { return attrs.has(String(k)) ? attrs.get(String(k)) : null; },
      removeAttribute(k) { attrs.delete(String(k)); },
      hasAttribute(k) { return attrs.has(String(k)); },
      addEventListener() {}, removeEventListener() {},
      querySelector() { return makeEl("c"); }, querySelectorAll() { return []; },
      appendChild(c) { return c; }, removeChild(c) { return c; }, insertBefore(c) { return c; },
      getBoundingClientRect() { return { top: 0, left: 0, width: 0, height: 0, right: 0, bottom: 0 }; },
      getContext() { return null; }, toDataURL() { return ""; },
      scrollIntoView() {}, focus() {}, select() {}, click() {}, closest() { return null; }
    };
    return el;
  };
  for (const m of html.matchAll(/\bid="([^"]+)"/g)) elements.set(m[1], makeEl(m[1]));

  const sandbox = {
    console, Math, Date, JSON, Array, Object, Number, String, Boolean, RegExp, Map, Set, Error, TypeError, Promise,
    URLSearchParams, Uint8Array, Buffer,
    parseInt, parseFloat, isNaN, isFinite, encodeURIComponent, decodeURIComponent,
    setTimeout: () => 1, clearTimeout: () => {}, setInterval: () => 1, clearInterval: () => {},
    requestAnimationFrame: () => 1, cancelAnimationFrame: () => {},
    getComputedStyle: () => ({ getPropertyValue: () => "" }),
    matchMedia: () => ({ matches: false, addEventListener() {}, removeEventListener() {} }),
    print() {},
    localStorage: { getItem: () => null, setItem() {}, removeItem() {} },
    navigator: { clipboard: { writeText: async () => {} } },
    location: { href: "https://agungsync11-del.github.io/SALES-PLANSA-A2/", origin: "https://agungsync11-del.github.io", search: "", hash: "" },
    history: { replaceState() {} },
    fetch: async () => ({ ok: false, json: async () => ({}), text: async () => "" }),
    XLSX,
    document: {
      getElementById: id => elements.get(id) || null,
      querySelector: sel => sel.startsWith("#") ? (elements.get(sel.slice(1)) || null) : makeEl(sel),
      querySelectorAll: () => [],
      createElement: tag => makeEl(tag),
      body: makeEl("body"), documentElement: makeEl("html"),
      addEventListener() {}, removeEventListener() {}
    },
    window: null
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;
  vm.createContext(sandbox);
  vm.runInContext(mainScript, sandbox);

  return {
    parseBuffer(buf, expectedMode, fileName, syncedAtWib) {
      sandbox.__buf = new Uint8Array(buf);
      sandbox.__meta = { fileName, lastUpdated: syncedAtWib };
      sandbox.__expected = expectedMode;
      const parsed = vm.runInContext(`(() => {
        const wb = readWorkbookFast(__buf, "array");
        const detected = detectWorkbookMode(wb, __expected);
        return parseSalesPlanWorkbook(wb, __meta, detected);
      })()`, sandbox);
      if (parsed && parsed.meta) {
        parsed.meta.syncSource = "github-actions";
        parsed.meta.lastUpdated = syncedAtWib;
      }
      return parsed;
    }
  };
}

/* ============================================================================
   GOOGLE SERVICE ACCOUNT JWT (OPTIONAL — FOR PRIVATE DRIVE FOLDERS)
   ============================================================================ */
async function getServiceAccountToken(saJsonStr) {
  const sa = JSON.parse(saJsonStr);
  const now = Math.floor(Date.now() / 1000);
  const header = Buffer.from(JSON.stringify({ alg: "RS256", typ: "JWT" })).toString("base64url");
  const claim = Buffer.from(JSON.stringify({
    iss: sa.client_email,
    scope: "https://www.googleapis.com/auth/drive.readonly",
    aud: "https://oauth2.googleapis.com/token",
    iat: now,
    exp: now + 3600
  })).toString("base64url");
  const unsigned = `${header}.${claim}`;
  const sig = crypto.createSign("RSA-SHA256").update(unsigned).sign(sa.private_key, "base64url");
  const resp = await fetch("https://oauth2.googleapis.com/token", {
    method: "POST",
    headers: { "Content-Type": "application/x-www-form-urlencoded" },
    body: new URLSearchParams({
      grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
      assertion: `${unsigned}.${sig}`
    })
  });
  const data = await resp.json();
  if (!resp.ok || !data.access_token) {
    throw new Error("Service Account OAuth gagal: " + JSON.stringify(data));
  }
  return data.access_token;
}

/* ============================================================================
   SOURCE 1 & 2: GOOGLE DRIVE API v3 (SERVICE ACCOUNT OR API KEY)
   ============================================================================ */
async function listFolderViaApi(folderId, { accessToken, apiKey }, depth = 0, acc = []) {
  const q = encodeURIComponent(`'${folderId}' in parents and trashed = false`);
  const keyParam = apiKey ? `&key=${encodeURIComponent(apiKey)}` : "";
  const url = `https://www.googleapis.com/drive/v3/files?q=${q}&orderBy=modifiedTime%20desc&pageSize=100&fields=files(id,name,mimeType,modifiedTime,size)&supportsAllDrives=true&includeItemsFromAllDrives=true${keyParam}`;
  const headers = accessToken ? { Authorization: `Bearer ${accessToken}` } : {};
  const resp = await fetch(url, { headers });
  const data = await resp.json();
  if (!resp.ok) throw new Error(`Drive API list error (${resp.status}): ${data.error?.message || resp.statusText}`);

  for (const f of (data.files || [])) {
    if (f.mimeType === "application/vnd.google-apps.folder") {
      if (depth < 2) await listFolderViaApi(f.id, { accessToken, apiKey }, depth + 1, acc);
      continue;
    }
    const isSheet = f.mimeType === "application/vnd.google-apps.spreadsheet";
    const isExcel =
      f.mimeType === "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" ||
      f.mimeType === "application/vnd.ms-excel" ||
      /\.xlsx?$/i.test(f.name);
    if (!isSheet && !isExcel) continue;
    acc.push({
      id: f.id,
      name: f.name,
      mimeType: f.mimeType,
      isGoogleSheet: isSheet,
      modifiedTime: f.modifiedTime || "",
      effectiveMs: Date.parse(f.modifiedTime || "") || 0,
      category: classifyFile(f.name)
    });
  }
  return acc;
}

async function downloadViaApi(item, { accessToken, apiKey }) {
  const keyParam = apiKey ? `&key=${encodeURIComponent(apiKey)}` : "";
  const url = item.isGoogleSheet
    ? `https://www.googleapis.com/drive/v3/files/${item.id}/export?mimeType=application/vnd.openxmlformats-officedocument.spreadsheetml.sheet${keyParam}`
    : `https://www.googleapis.com/drive/v3/files/${item.id}?alt=media${keyParam}`;
  const headers = accessToken ? { Authorization: `Bearer ${accessToken}` } : {};
  const resp = await fetch(url, { headers, redirect: "follow" });
  if (!resp.ok) throw new Error(`Drive API download failed (${resp.status}) for ${item.name}`);
  const buf = Buffer.from(await resp.arrayBuffer());
  if (!isValidZipOrXls(buf)) throw new Error(`Downloaded content for ${item.name} is not valid Excel`);
  return buf;
}

/* ============================================================================
   SOURCE 3: PUBLIC FOLDER AUTO-SCAN (ZERO API KEY / ZERO CODE.GS!)
   ============================================================================ */
function decodeHtmlEntities(s) {
  return String(s || "")
    .replace(/&amp;/g, "&")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&#39;/g, "'");
}

async function listPublicFolder(folderId) {
  const url = `https://drive.google.com/embeddedfolderview?id=${encodeURIComponent(folderId)}#list`;
  const resp = await fetch(url, {
    headers: { "User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/126.0.0.0 Safari/537.36" },
    redirect: "follow"
  });
  const html = await resp.text();
  if (!resp.ok || html.includes("ServiceLogin") || html.includes("accounts.google.com/v3/signin")) {
    throw new Error("Folder Google Drive masih Private (butuh akses 'Anyone with the link: Viewer' atau Service Account).");
  }

  const items = [];
  const seen = new Set();
  // Match flip-entry blocks in Google Drive embeddedfolderview
  const entryRe = /<div[^>]+class="flip-entry"[^>]+id="entry-([^"]+)"[\s\S]*?<a[^>]+href="([^"]+)"[\s\S]*?<div[^>]+class="flip-entry-title"[^>]*>([\s\S]*?)<\/div>[\s\S]*?(?:<div[^>]+class="flip-entry-last-modified"[^>]*>([\s\S]*?)<\/div>)?/gi;
  let m;
  while ((m = entryRe.exec(html)) !== null) {
    const id = m[1].trim();
    const href = m[2].trim();
    const name = decodeHtmlEntities(m[3].replace(/<[^>]+>/g, "").trim());
    const modText = decodeHtmlEntities((m[4] || "").replace(/<[^>]+>/g, "").trim());
    if (!id || seen.has(id)) continue;
    seen.add(id);
    const isGoogleSheet = href.includes("/spreadsheets/d/");
    items.push({
      id,
      name,
      href,
      isGoogleSheet,
      modifiedTime: modText,
      effectiveMs: Date.parse(modText) || 0,
      category: classifyFile(name)
    });
  }

  // Fallback simpler regex if Google changes entry wrapper markup
  if (!items.length) {
    const linkRe = /href="https:\/\/(?:docs|drive)\.google\.com\/(?:spreadsheets|file)\/d\/([a-zA-Z0-9_-]{15,})\/[^"]*"[^>]*>[\s\S]*?<div[^>]*class="flip-entry-title"[^>]*>([\s\S]*?)<\/div>/gi;
    while ((m = linkRe.exec(html)) !== null) {
      const id = m[1].trim();
      const name = decodeHtmlEntities(m[2].replace(/<[^>]+>/g, "").trim());
      if (!id || seen.has(id)) continue;
      seen.add(id);
      items.push({
        id,
        name,
        isGoogleSheet: m[0].includes("/spreadsheets/d/"),
        modifiedTime: "",
        effectiveMs: 0,
        category: classifyFile(name)
      });
    }
  }
  return items;
}

async function downloadPublicFile(fileId, fileName, preferSheet = false) {
  const candidates = preferSheet
    ? [
        `https://docs.google.com/spreadsheets/d/${fileId}/export?format=xlsx`,
        `https://drive.usercontent.google.com/download?id=${fileId}&export=download&confirm=t`,
        `https://drive.google.com/uc?export=download&id=${fileId}`
      ]
    : [
        `https://drive.usercontent.google.com/download?id=${fileId}&export=download&confirm=t`,
        `https://docs.google.com/spreadsheets/d/${fileId}/export?format=xlsx`,
        `https://drive.google.com/uc?export=download&id=${fileId}`
      ];

  let lastErr = "";
  for (const url of candidates) {
    try {
      const resp = await fetch(url, {
        headers: { "User-Agent": "Mozilla/5.0 (X11; Linux x86_64) AppleWebKit/537.36 Chrome/126.0.0.0 Safari/537.36" },
        redirect: "follow"
      });
      if (!resp.ok) { lastErr = `HTTP ${resp.status} (${url})`; continue; }
      const buf = Buffer.from(await resp.arrayBuffer());
      if (isValidZipOrXls(buf)) {
        // Also try extracting filename from Content-Disposition if missing
        let resolvedName = fileName;
        if (!resolvedName) {
          const cd = resp.headers.get("content-disposition") || "";
          const fnMatch = cd.match(/filename\*?=(?:UTF-8'')?"?([^";\n]+)"?/i);
          if (fnMatch) resolvedName = decodeURIComponent(fnMatch[1].trim());
        }
        return { buf, fileName: resolvedName || `${fileId}.xlsx` };
      }
      lastErr = `Bukan file Excel valid (${buf.length} bytes, mungkin akses file masih Private)`;
    } catch (e) {
      lastErr = String(e.message || e);
    }
  }
  throw new Error(`Gagal mengunduh file ${fileName || fileId}: ${lastErr}`);
}

function pickBestForCategory(items, cat) {
  const matches = items.filter(x => x.category === cat);
  if (!matches.length) return null;
  if (cat === "CVM") {
    const exact = matches.find(x => normName(x.name).includes("TRACKING CVM"));
    if (exact) return exact;
  }
  if (cat === "MF") {
    const exact = matches.find(x => normName(x.name).includes("REPORT ST") && normName(x.name).includes("MANFEE") && normName(x.name).includes("DESEMBER"));
    if (exact) return exact;
    const pref = matches.find(x => normName(x.name).includes("REPORT ST") && normName(x.name).includes("MANFEE"));
    if (pref) return pref;
  }
  matches.sort((a, b) => (b.effectiveMs || 0) - (a.effectiveMs || 0));
  return matches[0];
}

/* ============================================================================
   MAIN SYNC PIPELINE
   ============================================================================ */
async function main() {
  const args = process.argv.slice(2);
  const localMode = args.includes("--local");
  const syncedAt = new Date();
  const syncedAtIso = syncedAt.toISOString();
  const syncedAtWib = formatWib(syncedAt);

  fs.mkdirSync(DATA_DIR, { recursive: true });
  const parser = loadIndexParserEngine();

  // Load existing manifest to preserve previously synced categories if one temporarily fails
  const manifestPath = path.join(DATA_DIR, "manifest.json");
  let prevManifest = { datasets: {} };
  if (fs.existsSync(manifestPath)) {
    try { prevManifest = JSON.parse(fs.readFileSync(manifestPath, "utf8")); } catch {}
  }

  const results = {};
  const errors = [];
  const ALL_CATS = ["SA", "PV", "MF", "CVM"];

  if (localMode) {
    const localFiles = [
      { mode: "SA", path: "/home/antigravity/SALES_PLAN_SA_V2.xlsx" },
      { mode: "MF", path: "/home/antigravity/REPORT_ST_&_MANFEE_DESEMBER_-_Copy.xlsx" },
      { mode: "CVM", path: "/home/antigravity/upload/8e874e2c-8aa8-4eff-95d1-b65e4e32397d/TRACKING_CVM_DESEMBER.xlsx" }
    ];
    for (const lf of localFiles) {
      if (!fs.existsSync(lf.path)) continue;
      const buf = fs.readFileSync(lf.path);
      const parsed = parser.parseBuffer(buf, lf.mode, path.basename(lf.path), syncedAtWib);
      results[lf.mode] = { parsed, fileName: path.basename(lf.path), fileId: "local", modifiedTime: syncedAtIso };
    }
  } else {
    const saSecret = (process.env.GDRIVE_SERVICE_ACCOUNT_JSON || "").trim();
    const apiKey = (process.env.GOOGLE_DRIVE_API_KEY || "").trim();
    const gasUrl = (process.env.DRIVE_APPS_SCRIPT_URL || "").trim();

    if (saSecret || apiKey) {
      const auth = saSecret ? { accessToken: await getServiceAccountToken(saSecret) } : { apiKey };
      console.log(`Listing folder BEKASI BARU via Drive API (${saSecret ? "Service Account" : "API Key"})...`);
      const items = await listFolderViaApi(FOLDER_ID, auth);
      console.log(`Ditemukan ${items.length} file spreadsheet:`, items.map(x => `${x.category || "?"}:${x.name}`));

      for (const cat of ALL_CATS) {
        try {
          const item = (EXPLICIT_IDS[cat] && items.find(x => x.id === EXPLICIT_IDS[cat])) || pickBestForCategory(items, cat);
          if (!item) { console.warn(`[SKIP] Kategori ${cat} belum ditemukan di folder.`); continue; }
          console.log(`[SYNC ${cat}] Downloading "${item.name}" (${item.id})...`);
          const buf = await downloadViaApi(item, auth);
          const parsed = parser.parseBuffer(buf, cat, item.name, syncedAtWib);
          results[cat] = { parsed, fileName: item.name, fileId: item.id, modifiedTime: item.modifiedTime || syncedAtIso };
        } catch (e) {
          errors.push(`${cat}: ${e.message}`);
          console.error(`[ERR ${cat}]`, e.message);
        }
      }
    } else if (gasUrl) {
      console.log("Syncing via DRIVE_APPS_SCRIPT_URL secret...");
      for (const cat of ALL_CATS) {
        try {
          const u = new URL(gasUrl);
          u.searchParams.set("category", cat);
          if (cat === "CVM") u.searchParams.set("match", "Tracking CVM");
          u.searchParams.set("_t", String(Date.now()));
          const resp = await fetch(u.toString(), { redirect: "follow" });
          const data = await resp.json();
          if (!data.ok || !data.base64) throw new Error(data.error || "No base64 returned");
          const buf = Buffer.from(data.base64, "base64");
          const parsed = parser.parseBuffer(buf, cat, data.fileName || `${cat}.xlsx`, syncedAtWib);
          results[cat] = { parsed, fileName: data.fileName, fileId: data.fileId || "", modifiedTime: data.lastUpdated || syncedAtIso };
        } catch (e) {
          errors.push(`${cat}: ${e.message}`);
          console.error(`[ERR ${cat}]`, e.message);
        }
      }
    } else {
      // Zero-config Public Folder Scan + Direct File IDs fallback
      console.log(`Scanning public folder BEKASI BARU (${FOLDER_ID})...`);
      let items = [];
      try {
        items = await listPublicFolder(FOLDER_ID);
        console.log(`Ditemukan ${items.length} file di folder publik:`, items.map(x => `${x.category || "?"}:${x.name}`));
      } catch (e) {
        console.warn("Auto-scan folder publik gagal, mencoba fallback File ID eksplisit:", e.message);
        errors.push(`FolderScan: ${e.message}`);
      }

      for (const cat of ALL_CATS) {
        try {
          const scanned = pickBestForCategory(items, cat);
          const fileId = scanned?.id || EXPLICIT_IDS[cat];
          if (!fileId) {
            console.warn(`[SKIP] Kategori ${cat}: tidak ditemukan di scan folder & ${cat}_FILE_ID belum diset.`);
            continue;
          }
          const fileName = scanned?.name || "";
          console.log(`[SYNC ${cat}] Downloading "${fileName || fileId}"...`);
          const dl = await downloadPublicFile(fileId, fileName, !!scanned?.isGoogleSheet);
          const parsed = parser.parseBuffer(dl.buf, cat, dl.fileName, syncedAtWib);
          results[cat] = { parsed, fileName: dl.fileName, fileId, modifiedTime: scanned?.modifiedTime || syncedAtIso };
        } catch (e) {
          errors.push(`${cat}: ${e.message}`);
          console.error(`[ERR ${cat}]`, e.message);
        }
      }
    }
  }

  const manifest = {
    schemaVersion: 1,
    source: "github-actions",
    folderId: FOLDER_ID,
    syncedAt: syncedAtIso,
    syncedAtWib,
    datasets: { ...(prevManifest.datasets || {}) }
  };

  let writtenCount = 0;
  for (const cat of ALL_CATS) {
    const res = results[cat];
    if (!res || !res.parsed) continue;
    const jsonStr = JSON.stringify(res.parsed);
    const hash = sha256Short(jsonStr);
    const outPath = path.join(DATA_DIR, `${cat.toLowerCase()}.json`);
    fs.writeFileSync(outPath, jsonStr, "utf8");
    const countInfo = cat === "MF"
      ? `${res.parsed.outlets?.length || 0} outlets, ${res.parsed.sfs?.length || 0} SFs`
      : cat === "CVM"
        ? `${res.parsed.outlets?.length || 0} PJP outlets, ${res.parsed.sfs?.length || 0} SFs`
        : `${res.parsed.pjpOutlets?.length || 0} outlets, ${res.parsed.sfList?.length || 0} SFs`;
    console.log(`[OK ${cat}] Wrote data/${cat.toLowerCase()}.json (${(jsonStr.length / 1024).toFixed(1)} KB | ${countInfo})`);
    manifest.datasets[cat] = {
      file: `data/${cat.toLowerCase()}.json`,
      fileName: res.fileName,
      fileId: res.fileId,
      period: res.parsed.meta?.period || "",
      modifiedTime: res.modifiedTime,
      syncedAt: syncedAtIso,
      syncedAtWib,
      hash,
      bytes: jsonStr.length
    };
    writtenCount++;
  }

  if (writtenCount === 0) {
    console.error("Tidak ada dataset yang berhasil di-sync! Detail error:", errors);
    process.exit(1);
  }

  fs.writeFileSync(manifestPath, JSON.stringify(manifest, null, 2) + "\n", "utf8");
  console.log(`[DONE] Manifest diperbarui (${writtenCount} modul). Errors: ${errors.length ? errors.join(" | ") : "none"}`);
}

main().catch(err => {
  console.error("[FATAL]", err);
  process.exit(1);
});
