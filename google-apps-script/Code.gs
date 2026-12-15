/**
 * Google Apps Script v6 — Multi-File Auto-Sync Bridge (SA, PV, Management Fee & Tracking CVM)
 * Folder Google Drive: "BEKASI BARU"
 * Folder ID: 1nE9FB3VIGKuNMwGh5D0QVKHfMbEejxqS
 *
 * Fitur v6:
 * - Mendukung 4 kategori file sekaligus di folder yang sama:
 *   1) SA  : "SALES PLAN SA V2.xlsx" (?category=SA)
 *   2) PV  : "Sales Plan PV Garut.xlsx" (?category=PV)
 *   3) MF  : "Report ST & manfee Desember" (?category=MF)
 *   4) CVM : "TRACKING CVM DESEMBER.xlsx" (?category=CVM)
 * - Normalisasi nama file (mengabaikan perbedaan huruf besar/kecil, "&", "_", "-", spasi ganda)
 *   sehingga "Report ST & manfee Desember", "Tracking CVM", maupun versi Google Sheets
 *   otomatis dikenali & diprioritaskan.
 * - Mengembalikan katalog file terbaru SA, PV, MF & CVM sekaligus (`catalog.SA`, `catalog.PV`, `catalog.MF`, `catalog.CVM`)
 * - Scan folder utama + subfolder (hingga 3 tingkat)
 * - Memilih file paling baru berdasarkan Math.max(dateCreated, lastUpdated)
 * - Mendukung file .xlsx, .xls, maupun Google Sheets (otomatis export ke .xlsx)
 * - Mendukung mode ?meta=1 untuk auto-check ringan tiap 60 detik di web
 *
 * PENTING SAAT UPDATE SCRIPT DI script.google.com:
 * 1. Tempel seluruh kode ini menggantikan kode lama lalu klik Save (Ctrl+S).
 * 2. Klik "Deploy" -> "Manage deployments" -> ikon pensil (Edit)
 *    -> Version: pilih "New version" -> klik "Deploy" (agar URL /exec TETAP SAMA).
 * 3. Pastikan "Execute as" = "Me" dan "Who has access" = "Anyone".
 */

const FOLDER_ID = "1nE9FB3VIGKuNMwGh5D0QVKHfMbEejxqS";
const SECRET_TOKEN = "";
const SCRIPT_VERSION = 6;

function normName(s) {
  return String(s || "")
    .toUpperCase()
    .replace(/\.XLSX?$/i, "")
    .replace(/[&_\-\.\(\)\[\]]+/g, " ")
    .replace(/\s+/g, " ")
    .trim();
}

function detectCategory(fileName) {
  const up = String(fileName || "").toUpperCase();
  const norm = normName(fileName);
  // Cek Tracking CVM lebih dulu
  const isCVM =
    norm.indexOf("TRACKING CVM") >= 0 ||
    /(^|[\s_\-\.\(\[])CVM([\s_\-\.\)\]]|$)/.test(up);
  if (isCVM) return "CVM";

  // Cek Management Fee (MF) sebelum SA/PV
  const isMF =
    norm.indexOf("MANFEE") >= 0 ||
    norm.indexOf("MANAGEMENT FEE") >= 0 ||
    norm.indexOf("REPORT ST") >= 0;
  if (isMF) return "MF";

  const isPV =
    /(^|[\s_\-\.\(\[])PV([\s_\-\.\)\]]|$)/.test(up) ||
    norm.indexOf("SALES PLAN PV") >= 0;
  if (isPV) return "PV";

  const isSA =
    /(^|[\s_\-\.\(\[])SA([\s_\-\.\)\]]|$)/.test(up) ||
    norm.indexOf("SALES PLAN SA") >= 0;
  if (isSA) return "SA";

  return "OTHER";
}

function collectExcelFiles(folder, depth, results) {
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.isTrashed()) continue;
    const mime = f.getMimeType();
    const name = f.getName();
    const low = name.toLowerCase();
    const isExcel =
      mime === MimeType.MICROSOFT_EXCEL ||
      mime === "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" ||
      mime === "application/vnd.ms-excel" ||
      low.endsWith(".xlsx") ||
      low.endsWith(".xls");
    const isGoogleSheet = mime === MimeType.GOOGLE_SHEETS;
    if (!isExcel && !isGoogleSheet) continue;

    const updatedMs = f.getLastUpdated().getTime();
    const createdMs = f.getDateCreated().getTime();
    const effectiveMs = Math.max(updatedMs, createdMs);
    results.push({
      file: f,
      id: f.getId(),
      name: name,
      norm: normName(name),
      folder: folder.getName(),
      category: detectCategory(name),
      mime: mime,
      isGoogleSheet: isGoogleSheet,
      updatedMs: updatedMs,
      createdMs: createdMs,
      effectiveMs: effectiveMs
    });
  }

  if (depth < 3) {
    const subs = folder.getFolders();
    while (subs.hasNext()) {
      const sub = subs.next();
      if (!sub.isTrashed()) collectExcelFiles(sub, depth + 1, results);
    }
  }
}

function toMeta(item) {
  if (!item) return null;
  return {
    fileId: item.id,
    fileName: item.name,
    fileFolder: item.folder,
    category: item.category,
    mimeType: item.mime,
    lastUpdated: new Date(item.effectiveMs).toISOString(),
    effectiveMs: item.effectiveMs,
    sizeBytes: item.file.getSize()
  };
}

function pickTargetFile(found, category, match, fileId) {
  if (fileId) {
    for (let i = 0; i < found.length; i++) {
      if (found[i].id === fileId) return found[i];
    }
  }

  const cat = String(category || "").trim().toUpperCase();
  const kwRaw = String(match || "").trim();
  const kwNorm = normName(kwRaw);

  // Prioritas 1: cocok kategori DAN keyword ternormalisasi (mis. "Report ST & manfee Desember")
  if (cat && kwNorm) {
    for (let i = 0; i < found.length; i++) {
      if (found[i].category === cat && found[i].norm.indexOf(kwNorm) >= 0) {
        return found[i];
      }
    }
  }

  // Prioritas 2 khusus CVM: utamakan file yang mengandung "TRACKING CVM"
  if (cat === "CVM") {
    for (let i = 0; i < found.length; i++) {
      if (found[i].category === "CVM" && found[i].norm.indexOf("TRACKING CVM") >= 0) {
        return found[i];
      }
    }
  }

  // Prioritas 2 khusus MF: utamakan file yang mengandung "REPORT ST" + "MANFEE"
  if (cat === "MF") {
    for (let i = 0; i < found.length; i++) {
      if (
        found[i].category === "MF" &&
        found[i].norm.indexOf("REPORT ST") >= 0 &&
        found[i].norm.indexOf("MANFEE") >= 0
      ) {
        return found[i];
      }
    }
  }

  // Prioritas 3: cocok kategori (SA, PV, MF, atau CVM) paling baru
  if (cat) {
    for (let i = 0; i < found.length; i++) {
      if (found[i].category === cat) return found[i];
    }
    for (let i = 0; i < found.length; i++) {
      if (found[i].norm.indexOf(cat) >= 0) return found[i];
    }
    return null;
  }

  // Prioritas 4: cocok keyword saja
  if (kwNorm) {
    for (let i = 0; i < found.length; i++) {
      if (found[i].norm.indexOf(kwNorm) >= 0) return found[i];
    }
    return null;
  }

  // Default: file paling baru secara keseluruhan
  return found[0] || null;
}

function doGet(e) {
  try {
    const params = (e && e.parameter) ? e.parameter : {};
    if (SECRET_TOKEN && params.token !== SECRET_TOKEN) {
      return jsonOut({ ok: false, scriptVersion: SCRIPT_VERSION, error: "Unauthorized: token tidak valid" });
    }

    const rootFolder = DriveApp.getFolderById(FOLDER_ID);
    const found = [];
    collectExcelFiles(rootFolder, 0, found);

    if (!found.length) {
      return jsonOut({
        ok: false,
        scriptVersion: SCRIPT_VERSION,
        folderName: rootFolder.getName(),
        error: "Belum ada file .xlsx / .xls / Google Sheets di dalam folder " + rootFolder.getName() + "."
      });
    }

    // Urutkan dari yang paling baru di-upload / diubah
    found.sort(function (a, b) { return b.effectiveMs - a.effectiveMs; });

    const latestSA = pickTargetFile(found, "SA", "", "");
    const latestPV = pickTargetFile(found, "PV", "", "");
    const latestMF = pickTargetFile(found, "MF", "Report ST & manfee Desember", "");
    const latestCVM = pickTargetFile(found, "CVM", "Tracking CVM", "");
    const catalog = {
      SA: toMeta(latestSA),
      PV: toMeta(latestPV),
      MF: toMeta(latestMF),
      CVM: toMeta(latestCVM)
    };

    const fileList = found.slice(0, 20).map(function (x) {
      return {
        id: x.id,
        name: x.name,
        category: x.category,
        folder: x.folder,
        lastUpdated: new Date(x.effectiveMs).toISOString()
      };
    });

    const reqCategory = String(params.category || "").trim().toUpperCase();
    const reqMatch = String(params.match || "").trim();
    const reqFileId = String(params.fileId || "").trim();
    const target = pickTargetFile(found, reqCategory, reqMatch, reqFileId);

    // Mode cek cepat (?meta=1) tanpa mengunduh isi file
    if (params.meta === "1" || params.meta === "true") {
      if (!target && (reqCategory || reqMatch)) {
        return jsonOut({
          ok: true,
          scriptVersion: SCRIPT_VERSION,
          folderId: FOLDER_ID,
          folderName: rootFolder.getName(),
          requestedCategory: reqCategory || null,
          fileId: null,
          fileName: null,
          catalog: catalog,
          availableFiles: fileList,
          warning: "File untuk kategori " + (reqCategory || reqMatch) + " belum ditemukan di folder " + rootFolder.getName()
        });
      }
      const chosen = target || found[0];
      return jsonOut({
        ok: true,
        scriptVersion: SCRIPT_VERSION,
        folderId: FOLDER_ID,
        folderName: rootFolder.getName(),
        requestedCategory: reqCategory || chosen.category,
        fileId: chosen.id,
        fileName: chosen.name,
        fileFolder: chosen.folder,
        category: chosen.category,
        mimeType: chosen.mime,
        lastUpdated: new Date(chosen.effectiveMs).toISOString(),
        effectiveMs: chosen.effectiveMs,
        sizeBytes: chosen.file.getSize(),
        catalog: catalog,
        availableFiles: fileList
      });
    }

    if (!target) {
      return jsonOut({
        ok: false,
        scriptVersion: SCRIPT_VERSION,
        folderId: FOLDER_ID,
        folderName: rootFolder.getName(),
        requestedCategory: reqCategory || null,
        catalog: catalog,
        availableFiles: fileList,
        error: "File kategori " + (reqCategory || reqMatch) + " belum ditemukan di folder " + rootFolder.getName() + ". Pastikan file 'Report ST & manfee Desember' (atau file sesuai kategori) ada di dalam folder."
      });
    }

    let bytes;
    if (target.isGoogleSheet) {
      const exportUrl =
        "https://docs.google.com/spreadsheets/d/" + target.id + "/export?format=xlsx";
      const resp = UrlFetchApp.fetch(exportUrl, {
        headers: { Authorization: "Bearer " + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() !== 200) {
        throw new Error("Gagal export Google Sheet '" + target.name + "': HTTP " + resp.getResponseCode());
      }
      bytes = resp.getContent();
    } else {
      bytes = target.file.getBlob().getBytes();
    }

    const base64 = Utilities.base64Encode(bytes);

    return jsonOut({
      ok: true,
      scriptVersion: SCRIPT_VERSION,
      folderId: FOLDER_ID,
      folderName: rootFolder.getName(),
      requestedCategory: reqCategory || target.category,
      fileId: target.id,
      fileName: target.name,
      fileFolder: target.folder,
      category: target.category,
      lastUpdated: new Date(target.effectiveMs).toISOString(),
      effectiveMs: target.effectiveMs,
      sizeBytes: bytes.length,
      catalog: catalog,
      availableFiles: fileList,
      base64: base64
    });
  } catch (err) {
    return jsonOut({
      ok: false,
      scriptVersion: SCRIPT_VERSION,
      error: String(err && err.message ? err.message : err)
    });
  }
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Opsional: Jalankan sekali di editor Apps Script untuk memasang trigger pengecekan harian pukul 08:00 WIB
function installDailySyncTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "dailyHealthCheck") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("dailyHealthCheck").timeBased().everyDays(1).atHour(8).create();
}

function dailyHealthCheck() {
  const rootFolder = DriveApp.getFolderById(FOLDER_ID);
  const found = [];
  collectExcelFiles(rootFolder, 0, found);
  found.sort(function (a, b) { return b.effectiveMs - a.effectiveMs; });
  const sa = pickTargetFile(found, "SA", "", "");
  const pv = pickTargetFile(found, "PV", "", "");
  const mf = pickTargetFile(found, "MF", "Report ST & manfee Desember", "");
  const cvm = pickTargetFile(found, "CVM", "Tracking CVM", "");
  Logger.log(
    "Daily Check " + rootFolder.getName() +
    " | SA=" + (sa ? sa.name : "-") +
    " | PV=" + (pv ? pv.name : "-") +
    " | MF=" + (mf ? mf.name : "-") +
    " | CVM=" + (cvm ? cvm.name : "-")
  );
}
