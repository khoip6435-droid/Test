(() => {
"use strict";
const $ = id => document.getElementById(id);
const fileInput = $("fileInput"), fileStatus = $("fileStatus"), barcodeInput = $("barcodeInput");
const scanStatus = $("scanStatus"), result = $("result"), resultSummary = $("resultSummary");
const resultFields = $("resultFields"), sourceList = $("sourceList"), camera = $("camera");
const cameraStage = $("cameraStage"), frozenFrame = $("frozenFrame"), flashButton = $("flashButton");
let dataSources = [], pendingColumnSourceId = null, reader = null, controls = null, lastScanned = "";
let flashOn = false, flashBusy = false, torchSupported = false;
let camState = "idle";      // idle | starting | live | frozen
let sessionId = 0;          // tăng mỗi khi mở/dừng/khóa: vô hiệu hóa tác vụ cũ
let pendingStart = null;
// Google Sheets nhiều sheet (kho IndexedDB "gsheets" riêng, tách hẳn khỏi file Excel cá nhân). Khai báo sớm vì các hàm phía trên đọc biến này.
let gsData = null, gsSyncing = false, gsLoadRun = Promise.resolve();
const PRICE_API = String(window.PRICE_API_URL || "").trim();    // lời hứa của lần mở camera đang chạy
// ===================== HẠ TẦNG HIỆU NĂNG =====================
// Nhường luồng chính (ưu tiên scheduler.yield, dự phòng setTimeout) để giao diện luôn phản hồi.
const yieldToMain = () => (globalThis.scheduler && typeof scheduler.yield === "function") ? scheduler.yield() : new Promise(r => setTimeout(r, 0));
// Chia vòng lặp dài thành các lát ~10ms: gọi `await slice()` trong vòng lặp (chỉ đo giờ mỗi 128 vòng cho nhẹ).
function makeSlicer(budgetMs = 10) {
  let last = performance.now(), n = 0;
  return async function slice() {
    if ((++n & 127) !== 0) return false;
    if (performance.now() - last < budgetMs) return false;
    await yieldToMain(); last = performance.now(); return true;
  };
}
function afterPaint(fn) {            // chạy sau khi trình duyệt đã vẽ khung đầu tiên (dự phòng 500ms nếu rAF bị tạm dừng)
  let done = false; const run = () => { if (done) return; done = true; fn(); };
  requestAnimationFrame(() => setTimeout(run, 0)); setTimeout(run, 500);
}
// Đo hiệu năng ngay trên điện thoại: mở trang với ?perf=1 để xem số liệu ở chân trang.
const PERF_ON = /[?&]perf=1\b/.test(location.search), perfLines = [], perfLong = [];
if (PERF_ON) { try { new PerformanceObserver(l => l.getEntries().forEach(e => perfLong.push(e.duration))).observe({ entryTypes: ["longtask"] }); } catch (e) {} }
function perfNote(label, t0) {
  if (!PERF_ON) return;
  perfLines.push(`${label}: ${Math.round(performance.now() - t0)}ms`);
  const el = document.getElementById("perfNote");
  if (el) el.textContent = perfLines.join(" · ") + ` · tác vụ dài >50ms: ${perfLong.length}` + (perfLong.length ? ` (lớn nhất ${Math.round(Math.max(...perfLong))}ms)` : "");
}
// Thư viện ngoài chỉ tải khi cần; mỗi thư viện một lần, có hạn chờ, có nguồn dự phòng (cùng phiên bản), lỗi thì cho phép thử lại.
const LIBS = {
  xlsx:  { label: "đọc Excel", check: () => window.XLSX,
           urls: ["https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js", "https://unpkg.com/xlsx@0.18.5/dist/xlsx.full.min.js"] },
  zxing: { label: "camera",    check: () => window.ZXingBrowser,
           urls: ["https://unpkg.com/@zxing/browser@0.1.5/umd/zxing-browser.min.js", "https://cdn.jsdelivr.net/npm/@zxing/browser@0.1.5/umd/zxing-browser.min.js"] }
};
const libPromises = new Map();
function loadScript(url, timeoutMs) {
  return new Promise((resolve, reject) => {
    const el = document.createElement("script"); let done = false;
    const end = (fn, v) => { if (done) return; done = true; clearTimeout(timer); if (fn === reject) el.remove(); fn(v); };
    const timer = setTimeout(() => end(reject, new Error("Hết thời gian chờ tải " + url)), timeoutMs);
    el.async = true; el.src = url;
    el.onload = () => end(resolve); el.onerror = () => end(reject, new Error("Không tải được " + url));
    document.head.appendChild(el);
  });
}
function loadLib(name) {
  const lib = LIBS[name];
  if (lib.check()) return Promise.resolve(lib.check());
  if (libPromises.has(name)) return libPromises.get(name);
  const promise = (async () => {
    for (const url of lib.urls) {
      try { await loadScript(url, 15000); if (lib.check()) return lib.check(); } catch (error) { console.warn(error.message); }
    }
    const err = new Error(`Không tải được thư viện ${lib.label} (mạng chậm hoặc bị chặn).`); err.name = "LibLoadError"; throw err;
  })();
  libPromises.set(name, promise);
  promise.catch(() => libPromises.delete(name));          // thất bại thì lần sau tải lại từ đầu
  return promise;
}
const fileStub = f => ({ name: f.name, size: f.size, type: f.type || "", lastModified: f.lastModified || Date.now() });   // chỉ giữ thông tin, nhả dữ liệu file khỏi RAM
const safeFeature = fn => { try { return !!fn(); } catch (e) { return false; } };
// Môi trường: kiểm tra TÍNH NĂNG thực tế; chuỗi User Agent chỉ dùng để gợi ý thông báo.
const ENV = {
  inAppUA: /FBAN|FBAV|FB_IAB|Instagram|Zalo|Line\/|MicroMessenger|Messenger|TikTok|Snapchat/i.test(navigator.userAgent || ""),
  // Chỉ ĐỌC thuộc tính cũng có thể ném lỗi (SecurityError) ở một số trình duyệt/WebView: mọi kiểm tra đều bọc an toàn.
  features: {
    secure: safeFeature(() => window.isSecureContext),
    indexedDB: safeFeature(() => window.indexedDB),
    cryptoSubtle: safeFeature(() => window.crypto && crypto.subtle),
    camera: safeFeature(() => navigator.mediaDevices && navigator.mediaDevices.getUserMedia)
  }
};

// ---- Cấu hình đọc Excel ----
const READ_ALL_SHEETS = true;      // mặc định chọn mọi sheet có cột mã vạch; false = mặc định chỉ chọn sheet đầu tiên
const SKIP_HIDDEN_SHEETS = true;   // mặc định không chọn sheet đang ẩn (thường là dữ liệu cũ)
const GTIN_LOOSE_MATCH = true;     // so khớp EAN/UPC dạng 8-14 số theo chuẩn 14 số (khác nhau số 0 đầu vẫn khớp)

// ===================== LƯU TRỮ BỀN VỮNG (IndexedDB) =====================
// Hai kho: "files" (nội dung file gốc, ArrayBuffer) và "sources" (cấu hình nhẹ: nhãn, thứ tự, sheet, cột...).
// Tách đôi để đổi cấu hình không phải ghi lại cả file. Mọi thao tác DB chạy lần lượt qua dbEnqueue().
const DB_NAME = "barcode-lookup-db", DB_VERSION = 3, SCHEMA_VERSION = 1;
const STORE_FILES = "files", STORE_SOURCES = "sources", STORE_PRICES = "prices", STORE_GS = "gsheets";
let dbPromise = null, dbQueue = Promise.resolve(), restoring = false, restoreBlocked = false, restoreRun = null, persistState = "unknown";

// Safari cũ (iOS < 14) chưa có Blob.arrayBuffer(): dùng FileReader thay thế.
function readBuffer(file) {
  if (typeof file.arrayBuffer === "function") return file.arrayBuffer();
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = () => reject(r.error || new Error("Không đọc được file."));
    r.readAsArrayBuffer(file);
  });
}
function describeDbError(error) {
  const n = error?.name || "", m = String(error?.message || error || "");
  if (n === "QuotaExceededError") return "Hết dung lượng lưu trữ của trình duyệt. Hãy xóa bớt file hoặc giải phóng bộ nhớ thiết bị.";
  if (n === "TimeoutError") return "Trình duyệt không phản hồi khi truy cập bộ nhớ lưu trữ. Hãy đóng hẳn Safari/Chrome, mở lại trang rồi thử lại.";
  if (/connection.*(lost|clos)/i.test(m) || (n === "InvalidStateError" && /clos/i.test(m))) return "Kết nối bộ nhớ lưu trữ bị ngắt (thường xảy ra khi iPhone chuyển ứng dụng). Hãy tải lại trang rồi thử lại.";
  if (n === "SecurityError" || n === "InvalidStateError") return "Trình duyệt đang chặn lưu trữ (chế độ riêng tư hoặc đã tắt dữ liệu trang web).";
  if (n === "UnknownError") return "Trình duyệt báo lỗi lưu trữ không rõ nguyên nhân (có thể thiếu dung lượng). Hãy tải lại trang rồi thử lại.";
  return m;
}
// Lỗi tạm thời đặc trưng của Safari/iOS (kết nối IndexedDB bị ngắt, mở DB không phản hồi): thử lại một lần.
function isRetryableDbError(error) {
  const n = error?.name || "", m = String(error?.message || "");
  return n === "TimeoutError" || n === "InvalidStateError" || /connection.*(lost|clos)/i.test(m);
}
function openDatabase() {
  if (dbPromise) return dbPromise;
  dbPromise = new Promise((resolve, reject) => {
    if (!window.indexedDB) { reject(new Error("Trình duyệt này không hỗ trợ IndexedDB.")); return; }
    let req, timedOut = false;
    // Safari đôi khi không trả lời yêu cầu mở DB (đặc biệt ngay sau khi mở trình duyệt): đặt hạn chờ để không treo mãi.
    const timer = setTimeout(() => { timedOut = true; const e = new Error("Không mở được bộ nhớ lưu trữ (hết thời gian chờ)."); e.name = "TimeoutError"; reject(e); }, 10000);
    try { req = indexedDB.open(DB_NAME, DB_VERSION); } catch (error) { clearTimeout(timer); reject(error); return; }
    req.onupgradeneeded = e => {
      const db = req.result;
      if (e.oldVersion < 1) {
        db.createObjectStore(STORE_FILES, { keyPath: "id" });
        db.createObjectStore(STORE_SOURCES, { keyPath: "id" }).createIndex("order", "order");
      }
      // v2 (bản trước): kho "prices" cho một bảng giá. v3: kho "gsheets" cho nhiều sheet. Hai kho gốc (files, sources) và "prices" giữ nguyên, không xóa, không sửa bản ghi.
      if (!db.objectStoreNames.contains(STORE_PRICES)) db.createObjectStore(STORE_PRICES, { keyPath: "id" });
      if (!db.objectStoreNames.contains(STORE_GS)) db.createObjectStore(STORE_GS, { keyPath: "id" });
      // Phiên bản sau: thêm khối "if (e.oldVersion < 4) { ... }" tại đây, KHÔNG xóa kho cũ.
    };
    req.onsuccess = () => {
      clearTimeout(timer);
      const db = req.result;
      if (timedOut) { try { db.close(); } catch (e) {} return; }
      db.onversionchange = () => { db.close(); dbPromise = null; };   // nhường cho tab mở bản mới hơn
      db.onclose = () => { dbPromise = null; };                       // iOS có thể tự đóng kết nối khi chuyển ứng dụng
      resolve(db);
    };
    req.onerror = () => { clearTimeout(timer); reject(req.error || new Error("Không mở được cơ sở dữ liệu.")); };
    req.onblocked = () => console.warn("Cơ sở dữ liệu đang bị tab khác giữ, chờ tab đó đóng.");
  }).catch(error => { dbPromise = null; throw error; });
  return dbPromise;
}
// Chạy một giao dịch; chỉ resolve SAU KHI giao dịch hoàn tất (oncomplete), nên "đã lưu" luôn là thật.
function idbTx(stores, mode, work, retried = false) {
  return openDatabase().then(db => new Promise((resolve, reject) => {
    let tx, done = false;
    const timer = setTimeout(() => { try { tx && tx.abort(); } catch (e) {} const e = new Error("Quá thời gian chờ đọc/ghi bộ nhớ lưu trữ."); e.name = "TimeoutError"; finish(reject, e); }, 30000);
    const finish = (fn, v) => { if (done) return; done = true; clearTimeout(timer); fn(v); };
    try { tx = db.transaction(stores, mode); } catch (error) { finish(reject, error); return; }
    tx.oncomplete = () => finish(resolve);
    tx.onerror = () => finish(reject, tx.error);
    tx.onabort = () => finish(reject, tx.error || new Error("Giao dịch lưu trữ bị hủy."));
    try { work(tx); } catch (error) { try { tx.abort(); } catch (e) {} finish(reject, error); }
  })).catch(error => {
    if (!retried && isRetryableDbError(error)) {
      dbPromise = null;
      return new Promise(r => setTimeout(r, 400)).then(() => idbTx(stores, mode, work, true));
    }
    throw error;
  });
}
function dbEnqueue(task) {            // tuần tự hóa: lưu, xóa, khôi phục không bao giờ chạy chồng nhau
  const run = dbQueue.then(task);
  dbQueue = run.catch(() => {});
  return run;
}
function persistable(source) { return !!source.sheets && source.sheets.length > 0; }   // file đã đọc được
function sourceRecord(source) {
  const rank = Math.max(0, dataSources.filter(persistable).indexOf(source));          // thứ tự trong số file lưu được
  const dc = Array.isArray(source.displayColumns) ? source.displayColumns : source.headers.map((_, i) => i);
  return {
    id: source.id, schema: SCHEMA_VERSION, order: rank, role: rank === 0 ? "main" : "extra",
    name: source.file.name, label: source.label, fingerprint: source.fingerprint,
    selectedSheets: [...source.selectedSheets],
    barcodeName: source.barcodeIndex >= 0 ? (source.headers[source.barcodeIndex] ?? null) : null,
    hiddenColumns: source.headers.filter((_, i) => !dc.includes(i)),
    savedAt: Date.now()
  };
}
function saveFileToDB(source) {       // nội dung file gốc + cấu hình, trong MỘT giao dịch
  return dbEnqueue(async () => {
    if (!dataSources.includes(source)) return;
    const buffer = source.buffer || await readBuffer(source.file);     // dùng lại bản đã đọc, tránh đọc file lần thứ ba
    const rec = { id: source.id, schema: SCHEMA_VERSION, name: source.file.name, type: source.file.type || "", size: source.file.size, lastModified: source.file.lastModified || Date.now(), buffer };
    await idbTx([STORE_FILES, STORE_SOURCES], "readwrite", tx => {
      tx.objectStore(STORE_FILES).put(rec);
      tx.objectStore(STORE_SOURCES).put(sourceRecord(source));
    });
  });
}
function saveSourceConfig(source) {   // chỉ cấu hình (nhẹ), dùng khi đổi nhãn/sheet/cột
  return dbEnqueue(async () => {
    if (!dataSources.includes(source)) return;
    await idbTx([STORE_SOURCES], "readwrite", tx => { tx.objectStore(STORE_SOURCES).put(sourceRecord(source)); });
  });
}
// Chỉ đọc cấu hình (nhẹ) trước; nội dung từng file được lấy khi cần (loadFile) để không nạp mọi ArrayBuffer vào RAM cùng lúc.
function getSavedFiles() {
  return dbEnqueue(async () => {
    let sources = [];
    await idbTx([STORE_SOURCES], "readonly", tx => { tx.objectStore(STORE_SOURCES).getAll().onsuccess = e => { sources = e.target.result; }; });
    return sources.sort((a, b) => a.order - b.order).map(cfg => ({ cfg, loadFile: () => readSavedFileRecord(cfg.id) }));
  });
}
function readSavedFileRecord(id) {
  return dbEnqueue(async () => {
    let rec; await idbTx([STORE_FILES], "readonly", tx => { tx.objectStore(STORE_FILES).get(id).onsuccess = e => { rec = e.target.result; }; });
    return rec;
  });
}
function deleteSavedFile(id) {        // xóa một file và đánh lại thứ tự/vai trò các file còn lại
  return dbEnqueue(() => idbTx([STORE_FILES, STORE_SOURCES], "readwrite", tx => {
    tx.objectStore(STORE_FILES).delete(id);
    tx.objectStore(STORE_SOURCES).delete(id);
    dataSources.filter(s => s.blobSaved && persistable(s)).forEach(s => tx.objectStore(STORE_SOURCES).put(sourceRecord(s)));
  }));
}
function clearSavedData() {
  return dbEnqueue(() => idbTx([STORE_FILES, STORE_SOURCES], "readwrite", tx => {
    tx.objectStore(STORE_FILES).clear(); tx.objectStore(STORE_SOURCES).clear();
  }));
}
function flashStoreStatus(message, type = "", ms = 4500) {   // thông báo tự tắt, tránh làm rối giao diện
  const el = $("storeStatus"); setStatus(el, message, type);
  if (message && type !== "error") setTimeout(() => { if (el.textContent === message) setStatus(el, ""); }, ms);
}
async function requestPersistence() {
  try {
    if (!navigator.storage?.persist) persistState = "unsupported";
    else if (await navigator.storage.persisted()) persistState = "granted";
    else persistState = (await navigator.storage.persist()) ? "granted" : "denied";
  } catch (error) { persistState = "unsupported"; }
  updateStorageNote();
}
async function updateStorageNote() {
  const el = $("storageNote"); if (!el) return;
  if (!dataSources.some(s => s.blobSaved)) { el.textContent = ""; return; }
  let usage = "";
  try { const est = await navigator.storage?.estimate?.(); if (est?.usage != null) usage = ` Đã dùng khoảng ${(est.usage / 1048576).toFixed(1)} MB.`; } catch (error) {}
  const ios = /iPhone|iPad|iPod/.test(navigator.userAgent) || (/Macintosh/.test(navigator.userAgent) && navigator.maxTouchPoints > 1);
  const standalone = navigator.standalone === true || (window.matchMedia && matchMedia("(display-mode: standalone)").matches);
  let text = (persistState === "granted" ? "Dữ liệu được lưu bền vững trên thiết bị này." : "Dữ liệu được lưu trên thiết bị này; trình duyệt có thể xóa khi thiếu dung lượng nên hãy giữ lại file Excel gốc.") + usage;
  if (ios && !standalone && persistState !== "granted") text += " Trên iPhone, Safari có thể xóa dữ liệu web nếu bạn không mở trang này trong 7 ngày; hãy thêm trang vào Màn hình chính (Chia sẻ → Thêm vào MH chính) để giữ lâu hơn (bản trên Màn hình chính có bộ nhớ riêng, cần tải file lại một lần).";
  el.textContent = text;
}
// Lưu có trễ ngắn để gom nhiều thao tác đổi cấu hình liên tiếp; file mới thì lưu ngay.
function scheduleSave(source, immediate = false) {
  if (restoring || !persistable(source)) return;
  clearTimeout(source.saveTimer);
  source.savePending = true;
  source.saveTimer = setTimeout(() => persistSource(source), immediate ? 0 : 350);
}
async function persistSource(source) {
  source.savePending = false;
  if (!dataSources.includes(source)) return;
  const first = !source.blobSaved, hadFailed = source.saveState === "failed";
  try {
    if (first) { source.saveState = "saving"; renderSources(); flashStoreStatus(`Đang lưu “${source.label}” vào thiết bị…`); await saveFileToDB(source); source.blobSaved = true; source.buffer = null; source.file = fileStub(source.file); }   // đã lưu: nhả dữ liệu file khỏi RAM
    else await saveSourceConfig(source);
    if (!dataSources.includes(source)) return;
    source.saveState = "saved"; source.saveError = "";
    if (first) { renderSources(); flashStoreStatus(`Đã lưu “${source.label}” trên thiết bị.`, "success"); requestPersistence(); }
    else if (hadFailed) { renderSources(); flashStoreStatus("Đã lưu lại thành công.", "success"); }
  } catch (error) {
    source.buffer = null; let extra = "";
    if (error?.name === "QuotaExceededError") { try { const e = await navigator.storage?.estimate?.(); if (e?.quota) extra = ` (đã dùng ${(e.usage / 1048576).toFixed(0)} / ${(e.quota / 1048576).toFixed(0)} MB)`; } catch (e) {} }
    source.saveState = "failed"; source.saveError = describeDbError(error) + extra;
    setStatus($("storeStatus"), `Không thể lưu “${source.label}”: ${source.saveError} File vẫn dùng được trong phiên này nhưng sẽ mất khi tải lại trang.`, "error");
    renderSources();
  }
}
function flushPendingSaves() { dataSources.forEach(s => { if (s.savePending) { clearTimeout(s.saveTimer); persistSource(s); } }); }
function makeFileFromRecord(rec) {
  try { return new File([rec.buffer], rec.name, { type: rec.type || "", lastModified: rec.lastModified }); }
  catch (error) { const b = new Blob([rec.buffer], { type: rec.type || "" }); b.name = rec.name; b.lastModified = rec.lastModified; return b; }
}
// Khôi phục khi mở web: đọc lại file gốc đã lưu bằng chính logic đọc hiện có, áp lại cấu hình đã chọn.
function showRestoreRetry(message) {
  const st = $("storeStatus");
  setStatus(st, `${message} Dữ liệu đã lưu vẫn an toàn, chưa bị xóa.`, "error");
  const btn = document.createElement("button"); btn.id = "retryRestoreButton"; btn.type = "button"; btn.className = "light btn-sm"; btn.style.marginTop = "8px"; btn.textContent = "Thử lại";
  btn.addEventListener("click", () => restoreSavedFiles()); st.append(document.createElement("br"), btn);
}
// Khôi phục khi mở web: chỉ một lần chạy tại một thời điểm.
function restoreSavedFiles() {
  if (!restoreRun) restoreRun = doRestore()
    .catch(error => { restoring = false; document.body.classList.remove("restoring"); fileInput.disabled = false; setStatus($("storeStatus"), `Không thể khôi phục dữ liệu đã lưu: ${describeDbError(error)}`, "error"); })
    .finally(() => { restoreRun = null; });
  return restoreRun;
}
// Đọc lại file gốc bằng chính logic đọc hiện có, áp lại cấu hình; xử lý LẦN LƯỢT từng file và báo tiến độ.
async function doRestore() {
  const t0 = performance.now(), st = $("storeStatus");
  restoring = true; restoreBlocked = false; document.body.classList.add("restoring"); fileInput.disabled = true;
  updateSearchAvailability();
  setStatus(st, "Đang khôi phục dữ liệu đã lưu…");
  const finish = () => { restoring = false; document.body.classList.remove("restoring"); fileInput.disabled = false; renderSources(); setFileStatus(); };
  let saved, lastError = null;
  for (let attempt = 0; attempt < 3 && !saved; attempt++) {     // Safari có thể lỗi ở lần mở đầu tiên: thử lại tối đa 3 lần
    try { saved = await getSavedFiles(); }
    catch (error) { lastError = error; dbPromise = null; if (attempt < 2) await new Promise(r => setTimeout(r, 700)); }
  }
  if (!saved) {
    finish();
    setStatus(st, `Không thể khôi phục dữ liệu đã lưu: ${describeDbError(lastError)} Bạn vẫn có thể tải file để dùng trong phiên này (dữ liệu sẽ không được lưu lại).`, "error");
    return;
  }
  if (!saved.length) { finish(); flashStoreStatus("Chưa có file dữ liệu đã lưu.", "", 3000); return; }
  try { await loadLib("xlsx"); }                                  // chỉ tải thư viện Excel khi thực sự có file cần khôi phục
  catch (error) { finish(); restoreBlocked = true; showRestoreRetry(error.message); return; }
  const problems = [], purge = []; let restored = 0;
  for (let n = 0; n < saved.length; n++) {
    const { cfg, loadFile } = saved[n];
    const title = cfg.label || cfg.name;
    if (/\.csv$/i.test(cfg.name || "")) { purge.push(cfg.id); problems.push(`${title}: file CSV không còn được hỗ trợ nên đã bị xóa khỏi bộ nhớ`); continue; }
    setStatus(st, `Đang khôi phục dữ liệu (${n + 1}/${saved.length}): ${title}…`);
    await yieldToMain();                                          // để trình duyệt vẽ tiến độ trước khi làm việc nặng
    let rec;
    try { rec = await loadFile(); } catch (error) { problems.push(`${title}: ${describeDbError(error)}`); continue; }
    if (!rec || !rec.buffer || (cfg.schema || 1) > SCHEMA_VERSION) { problems.push(`${title}: ${!rec ? "thiếu nội dung file đã lưu" : "được lưu bởi phiên bản mới hơn"}`); continue; }
    const source = { id: cfg.id, file: fileStub(rec), label: cfg.label || cfg.name.replace(/\.(xlsx|xls)$/i, ""), fingerprint: cfg.fingerprint, status: "reading", headers: [], rows: [], rowMeta: [], sheetCount: 0, sheets: [], selectedSheets: [], index: new Map(), products: [], barcodeIndex: -1, errors: [], blobSaved: true, saveState: "saved", buildId: 0, buffer: null };
    dataSources.push(source); renderSources();
    try {
      source.sheets = await readWorkbook(source.file, rec.buffer);
      rec.buffer = null;                                          // đã đọc xong: nhả ArrayBuffer ngay
      const usable = new Set(source.sheets.filter(sh => sh.parsed).map(sh => sh.name));
      const chosen = (cfg.selectedSheets || []).filter(n2 => usable.has(n2));
      source.selectedSheets = chosen.length ? source.sheets.map(sh => sh.name).filter(n2 => chosen.includes(n2)) : defaultSheetSelection(source.sheets);
      const merged = await mergeSheets(source.sheets, source.selectedSheets);
      source.headers = merged.headers; source.rows = merged.rows; source.rowMeta = merged.meta; source.sheetCount = merged.sheetCount;
      const hidden = new Set(cfg.hiddenColumns || []);
      source.displayColumns = source.headers.map((_, i) => i).filter(i => !hidden.has(source.headers[i]));
      if (!source.headers.length) throw new Error("File không có tiêu đề cột.");
      let idx = cfg.barcodeName ? source.headers.indexOf(cfg.barcodeName) : -1;
      if (idx === -1) idx = detectBarcodeColumn(source.headers);
      if (idx === -1) { source.status = "pending"; renderSources(); showColumnPicker(source); }
      else await finalizeSource(source, idx);
      restored++;
    } catch (error) {
      source.status = "error"; source.errors = [error.message || "Không đọc lại được file đã lưu."]; source.products = [];
      problems.push(`${title}: ${error.message || "không đọc lại được"}`);
    }
  }
  finish();
  purge.forEach(id => deleteSavedFile(id).catch(() => {}));
  if (problems.length) setStatus(st, `Đã khôi phục ${restored}/${saved.length} file. Không khôi phục được: ${problems.join("; ")}. Hãy tải lại file Excel bị lỗi.`, "error");
  else flashStoreStatus(`Đã khôi phục ${restored} file đã lưu.`, "success");
  if (dataSources.some(s => s.status === "ready")) setStatus(scanStatus, "Dữ liệu đã được khôi phục. Bạn có thể nhập mã hoặc bật camera.", "success");
  perfNote(`Khôi phục ${restored} file`, t0);
  pwTrack("excel_restore", { restored_files: restored, total_files: saved.length });   // [bổ sung] chỉ số lượng file
  // Chỉ ĐỌC trạng thái lưu trữ bền vững; việc xin cấp quyền chỉ làm sau khi người dùng lưu file (tránh hộp thoại bất ngờ).
  try { navigator.storage?.persisted?.().then(v => { persistState = v ? "granted" : "denied"; updateStorageNote(); }).catch(() => updateStorageNote()); } catch (error) { updateStorageNote(); }
}

function setStatus(el, message, type="") { el.textContent = message; el.className = "status" + (type ? " " + type : ""); }
function normalizeHeader(value) {
  return String(value ?? "").trim().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"").replace(/đ/g,"d").replace(/[^a-z0-9]/g,"");
}
function barcodeString(value) {
  if (value === null || value === undefined) return "";
  let text = String(value).trim();
  // Sửa trường hợp Excel đọc mã số thành dạng số nguyên có đuôi .0.
  // Không bỏ số 0 ở đầu mã vạch.
  if (/^\d+\.0+$/.test(text)) text = text.replace(/\.0+$/, "");
  return text;
}
// Khóa so khớp: giữ nguyên mã hiển thị, chỉ dùng khóa này để tra cứu giữa nhiều file.
function keyOfCode(code) {
  if (GTIN_LOOSE_MATCH && /^\d{8,14}$/.test(code)) return code.padStart(14, "0");
  return code;
}
function matchKey(value) { return keyOfCode(barcodeString(value)); }
async function buildIndex(products, isStale = () => false) {
  const map = new Map(), slice = makeSlicer();
  for (let i = 0; i < products.length; i++) {
    const p = products[i], a = map.get(p.key);
    if (a) a.push(p); else map.set(p.key, [p]);
    if (await slice() && isStale()) return null;
  }
  return map;
}
function displayValue(value) { return value === null || value === undefined ? "" : String(value); }
function detectBarcodeColumn(columns) {
  const names = columns.map(normalizeHeader);
  const exact = ["barcode","ean","ean8","ean13","eanupc","eanupccode","ean13code","upca","upce","barcodevalue","mavach","mavachsanpham","masanphambarcode"];
  const matches = [];
  names.forEach((name,i) => { if (exact.includes(name)) matches.push(i); });
  if (matches.length === 1) return matches[0];
  if (matches.length > 1) return -1;
  const likely = names.map((name,i)=>({name,i})).filter(x=>/barcode|mavach|ean13|ean8|upca|upce/.test(x.name));
  return likely.length === 1 ? likely[0].i : -1;
}
function classifyField(header) {
  const n = normalizeHeader(header);
  // Chỉ ưu tiên các tên tương đối rõ; không suy đoán "giá" chung là giá bán hiện tại.
  if (/(giakhuyenmai|giakm|giabanmoi|giasaukhuyenmai|discountprice|saleprice|promotionalprice|currentprice|newprice)/.test(n)) return "price";
  if (/(giagoc|giabanle|giathuong|originalprice|regularprice|listprice|oldprice|retailprice)/.test(n)) return "oldPrice";
  if (/(phantramgiam|mucgiam|discountpercent|discountpercentage|giamgia)/.test(n)) return "discount";
  if (/(makhuyenmai|tenkhuyenmai|chuongtrinhkhuyenmai|promotioncode|promotionname|promo code)/.test(n)) return "promotion";
  if (/(tensanpham|tenhang|productname|itemname|producttitle)/.test(n)) return "name";
  return "other";
}
function findBarcodeDuplicates(rows, index) {
  // Mã lặp được giữ thành nhiều bản ghi riêng; không tự gộp hoặc loại file.
  // Việc phân biệt nguồn/CTKM dựa vào nhãn nguồn và dữ liệu từng dòng.
  return [];
}
// meta[i] = { sheet, line } cho từng dòng dữ liệu (sheet nào, dòng thật trong Excel).
async function validateRows(columns, rows, index, meta=[], isStale=()=>false) {
  const errors = [];
  if (!columns.length) errors.push("File không có tiêu đề cột.");
  if (index < 0 || index >= columns.length) errors.push("Chưa xác định cột mã vạch.");
  if (errors.length) return {errors,products:[]};
  const where = i => {
    const m = meta[i] || {};
    return `${m.sheet ? `Sheet "${m.sheet}", ` : ""}dòng ${m.line ?? i+2}`;
  };
  // Một lần duyệt: chuẩn hóa mã, tạo khóa, kiểm tra thiếu mã; bản ghi dùng CHÍNH mảng dòng (không nhân đôi bộ nhớ).
  const products = new Array(rows.length), slice = makeSlicer();
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i], code = barcodeString(row[index]);
    if (!code) errors.push(`${where(i)}: thiếu mã vạch.`);
    else products[i] = { barcode: code, key: keyOfCode(code), values: row, line: meta[i]?.line ?? i+2, sheet: meta[i]?.sheet || "" };
    if (await slice() && isStale()) return null;
  }
  errors.push(...findBarcodeDuplicates(rows,index));
  if (errors.length) return {errors,products:[]};
  return {errors,products};
}
// Có dữ liệu để tra cứu: ít nhất một file Excel hợp lệ HOẶC dữ liệu Google Sheets đã đồng bộ hợp lệ (không bắt buộc phải có Excel).
function gsReady() { return !!(gsData && Array.isArray(gsData.sheets) && gsData.sheets.some(s => s.rows && s.rows.length)); }
function hasAnyData() { return dataSources.some(s=>s.status==="ready" && s.products.length) || gsReady(); }
function updateSearchAvailability() {
  const ready = !restoring && hasAnyData();   // chưa quét khi đang khôi phục
  $("searchButton").disabled = !ready;
  updateUiState(ready);
  syncCameraUI();
}
// Chỉ phục vụ giao diện: hiện khối tra cứu khi đã có dữ liệu hợp lệ, đổi nhãn nút chọn file.
function updateUiState(ready) {
  document.body.classList.toggle("has-data", !!ready);
  document.body.classList.toggle("has-files", dataSources.length > 0);
  const label = $("fileLabel");
  if (label) label.textContent = dataSources.length ? "＋ Thêm file" : "📁 Chọn file Excel";
  const clearAll = $("clearAllButton"); if (clearAll) clearAll.hidden = !dataSources.length;
}
let renderQueued = false;
function renderSources() {          // gom nhiều yêu cầu vẽ liên tiếp thành MỘT lần vẽ ở khung hình kế tiếp
  if (renderQueued) return; renderQueued = true;
  const run = () => { if (!renderQueued) return; renderQueued = false; renderSourcesNow(); };
  requestAnimationFrame(run); setTimeout(run, 100);
}
function renderSourcesNow() {
  const frag = document.createDocumentFragment();
  sourceList.hidden = dataSources.length === 0;
  dataSources.forEach(source=>{
    const state = source.status==="ready"?"ready":source.status==="error"?"error":source.status==="pending"?"pending":"reading";
    const isMain = dataSources[0]?.id===source.id;
    const card=document.createElement("div"); card.className="source state-"+state;
    const top=document.createElement("div"); top.className="source-top";
    const info=document.createElement("div"); info.className="source-info";
    const role=document.createElement("span"); role.className="role "+(isMain?"role-main":"role-extra"); role.textContent=isMain?"File tổng":"File kèm theo";
    const title=document.createElement("strong"); title.className="source-name"; title.textContent=source.label || source.file.name;
    const filename=document.createElement("div"); filename.className="filename"; filename.textContent=source.file.name;
    const pill=document.createElement("span"); pill.className="pill "+(source.status==="ready"?"good":source.status==="error"?"bad":"warn"); pill.textContent=source.status==="ready"?`Hợp lệ · ${source.products.length} dòng${source.sheetCount>1?` · ${source.sheetCount} sheet`:""}`:source.status==="error"?"Có lỗi":source.status==="pending"?"Cần chọn cột mã vạch":"Đang đọc…";
    info.append(role,title,filename,pill);
    if(source.status==="ready"){const meta=document.createElement("div"); meta.className="meta-line"; meta.textContent=`${source.headers.length} cột · Cột mã vạch: ${source.headers[source.barcodeIndex]}`; info.append(meta);}
    if(source.saveState){const sv=document.createElement("div");sv.className="meta-line "+(source.saveState==="failed"?"save-bad":source.saveState==="saved"?"save-ok":"");sv.textContent=source.saveState==="saving"?"Đang lưu vào thiết bị…":source.saveState==="saved"?"💾 Đã lưu trên thiết bị":`⚠ Chưa lưu được: ${source.saveError||"lỗi lưu trữ"}`;info.append(sv);}
    const unused=(source.sheets||[]).filter(sh=>sh.parsed&&!source.selectedSheets.includes(sh.name)).map(sh=>sh.name);
    if(unused.length){const sk=document.createElement("div");sk.className="meta-line";sk.textContent="Không dùng sheet: "+unused.join("; ");info.append(sk);}
    const remove=document.createElement("button"); remove.className="light btn-sm"; remove.type="button"; remove.textContent="Xóa"; remove.setAttribute("aria-label","Xóa file "+source.file.name);
    remove.addEventListener("click",()=>{
      clearTimeout(source.saveTimer); source.savePending=false;
      dataSources=dataSources.filter(s=>s.id!==source.id); if(pendingColumnSourceId===source.id){pendingColumnSourceId=null;$("columnPicker").hidden=true;} renderSources(); updateSearchAvailability(); setFileStatus();
      if(source.blobSaved||source.saveState==="saving") deleteSavedFile(source.id).then(updateStorageNote).catch(error=>setStatus($("storeStatus"),`Không xóa được dữ liệu đã lưu của “${source.label}”: ${describeDbError(error)}`,"error"));
    });
    top.append(info,remove); card.append(top);
    if(source.status==="error" && source.errors?.length){
      const err=document.createElement("div"); err.className="status error"; err.textContent=source.errors.slice(0,8).join("\n")+(source.errors.length>8?`\n… còn ${source.errors.length-8} lỗi.`:""); card.append(err);
    }

    // ----- Khu vực tùy chỉnh (thu gọn; tự mở khi file lỗi hoặc cần chọn cột) -----
    const opts=document.createElement("details"); opts.className="source-options";
    opts.open = source.optionsOpen ?? (state==="error"||state==="pending");
    const optsSum=document.createElement("summary"); optsSum.textContent="Tùy chỉnh nguồn dữ liệu";
    optsSum.addEventListener("click",()=>{source.optionsOpen=!opts.open;});
    opts.append(optsSum);

    // Phần tùy chọn chỉ dựng khi người dùng mở ra (thẻ đang đóng không tốn DOM).
    const buildOptions=()=>{ opts.dataset.built="1";
    const g1=document.createElement("div"); g1.className="opt-group";
    const label=document.createElement("label"); label.className="opt-title"; label.textContent="Tên nguồn dữ liệu";
    const input=document.createElement("input"); input.type="text"; input.value=source.label; input.maxLength=80; input.setAttribute("aria-label","Nhãn nguồn "+source.file.name);
    input.addEventListener("change",()=>{source.label=input.value.trim()||source.file.name; scheduleSave(source); renderSources();});
    g1.append(label,input); opts.append(g1);

    // Chọn sheet sử dụng: có ở MỌI file (file tổng và file kèm theo).
    if((source.sheets||[]).length>1){
      const g2=document.createElement("div"); g2.className="opt-group";
      const t2=document.createElement("div"); t2.className="opt-title"; t2.textContent=`Sheet sử dụng (${source.selectedSheets.length}/${source.sheets.filter(sh=>sh.parsed).length})`;
      const h2=document.createElement("p"); h2.className="opt-help"; h2.textContent="Chỉ các sheet được tích mới dùng khi tra cứu. Sheet ẩn và sheet không có cột mã vạch mặc định không được chọn.";
      const noneHasCode=!source.sheets.some(sh=>sh.hasBarcode);
      const grid=document.createElement("div"); grid.className="display-grid";
      source.sheets.forEach(sh=>{
        const lab=document.createElement("label"); lab.className="display-option";
        const cb=document.createElement("input"); cb.type="checkbox"; cb.checked=source.selectedSheets.includes(sh.name);
        cb.disabled=!sh.parsed||(!noneHasCode&&!sh.hasBarcode)||source.status==="reading";
        cb.addEventListener("change",()=>toggleSheet(source,sh.name,cb.checked));
        const tags=[sh.hidden?"ẩn":"",sh.parsed?`${sh.rowCount} dòng`:"trống",sh.parsed&&!noneHasCode&&!sh.hasBarcode?"không có cột mã vạch":""].filter(Boolean).join(" · ");
        const span=document.createElement("span"); span.textContent=`${sh.name} (${tags})`;
        lab.append(cb,span); grid.append(lab);
      });
      g2.append(t2,h2,grid); opts.append(g2);
    }

    // Cột chứa mã vạch: đổi bất cứ lúc nào cho từng file.
    if(source.headers.length){
      const g3=document.createElement("div"); g3.className="opt-group";
      const t3=document.createElement("label"); t3.className="opt-title"; t3.textContent="Cột chứa mã vạch";
      const sel=document.createElement("select"); sel.setAttribute("aria-label","Vị trí cột mã vạch trong file "+source.file.name);
      source.headers.forEach((header,i)=>{
        const option=document.createElement("option"); option.value=String(i);
        option.textContent=`Cột ${i+1} — ${header || `Tiêu đề trống (${i+1})`}`; option.selected=(i===source.barcodeIndex); sel.append(option);
      });
      sel.disabled=source.status==="reading";
      sel.addEventListener("change",()=>{finalizeSource(source,Number(sel.value));});
      g3.append(t3,sel); opts.append(g3);
    }

    // Thông tin hiển thị khi tra cứu (danh sách cột có thể dài nên thu gọn riêng).
    if(!Array.isArray(source.displayColumns) && source.headers.length) source.displayColumns=source.headers.map((_,i)=>i);
    if(!Array.isArray(source.displayColumns)) source.displayColumns=[];
    const g4=document.createElement("div"); g4.className="opt-group";
    const dWrap=document.createElement("details"); dWrap.className="display-columns"; dWrap.open=!!source.displayOpen;
    const dSum=document.createElement("summary"); dSum.textContent=`Thông tin hiển thị khi tra cứu (${source.displayColumns.length}/${source.headers.length} cột)`;
    dSum.addEventListener("click",()=>{source.displayOpen=!dWrap.open;});
    const dHelp=document.createElement("p"); dHelp.textContent="Bỏ chọn cột không cần xem. Dữ liệu gốc trong Excel không bị xóa.";
    const dGrid=document.createElement("div"); dGrid.className="display-grid";
    const updateDisplayCount=()=>{dSum.textContent=`Thông tin hiển thị khi tra cứu (${source.displayColumns.length}/${source.headers.length} cột)`;};
    const dBar=document.createElement("div"); dBar.className="opt-actions";
    [["Chọn tất cả",true],["Bỏ chọn tất cả",false]].forEach(([text,all])=>{
      const btn=document.createElement("button"); btn.type="button"; btn.className="light btn-sm"; btn.textContent=text;
      btn.addEventListener("click",()=>{source.displayColumns=all?source.headers.map((_,i)=>i):[]; dGrid.querySelectorAll("input").forEach(c=>{c.checked=all;}); updateDisplayCount(); scheduleSave(source);});
      dBar.append(btn);
    });
    source.headers.forEach((header,i)=>{
      const optionLabel=document.createElement("label"); optionLabel.className="display-option";
      const cb=document.createElement("input"); cb.type="checkbox"; cb.checked=source.displayColumns.includes(i);
      cb.addEventListener("change",()=>{source.displayColumns=cb.checked?[...new Set([...source.displayColumns,i])]:source.displayColumns.filter(n=>n!==i); updateDisplayCount(); scheduleSave(source);});
      const span=document.createElement("span"); span.textContent=header||`Tiêu đề trống (cột ${i+1})`;
      optionLabel.append(cb,span); dGrid.append(optionLabel);
    });
    dWrap.append(dSum,dHelp,dBar,dGrid); g4.append(dWrap); opts.append(g4);

    };
    if(opts.open) buildOptions(); else opts.addEventListener("toggle",()=>{ if(opts.open && !opts.dataset.built) buildOptions(); });

    card.append(opts); frag.append(card);
  });
  sourceList.replaceChildren(frag);
  updateSearchAvailability();
}
function setFileStatus() {
  const ready=dataSources.filter(s=>s.status==="ready").length;
  const failed=dataSources.filter(s=>s.status==="error").length;
  if(!dataSources.length){setStatus(fileStatus,"");return;}
  setStatus(fileStatus,`${dataSources.length}/5 file đã thêm · ${ready} file hợp lệ${failed?` · ${failed} file có lỗi`:""}. Bấm “Tùy chỉnh” ở từng file để đổi tên, sheet hoặc cột.`,failed?"error":ready?"success":"");
}
function showColumnPicker(source) {
  pendingColumnSourceId=source.id;
  const select=$("barcodeColumn"); select.replaceChildren();
  source.headers.forEach((header,i)=>{const option=document.createElement("option");option.value=String(i);option.textContent=`${header||`Tiêu đề trống (cột ${i+1})`} — cột ${i+1}`;select.append(option);});
  $("columnPrompt").textContent=`File: ${source.file.name}. Chọn đúng cột chứa mã vạch.`;
  $("columnPicker").hidden=false;
}
async function finalizeSource(source,index) {
  const t0 = performance.now();
  const token = source.buildId = (source.buildId | 0) + 1, stale = () => token !== source.buildId;   // bỏ kết quả của lần tính đã cũ
  const validation = await validateRows(source.headers,source.rows,index,source.rowMeta||[],stale);
  if (!validation || stale()) return;
  let idx = null;
  if (!validation.errors.length) { idx = await buildIndex(validation.products,stale); if (!idx || stale()) return; }
  source.barcodeIndex=index;
  if(validation.errors.length){source.status="error";source.products=[];source.index=new Map();source.errors=validation.errors;}
  else {source.status="ready";source.products=validation.products;source.index=idx;source.errors=[];}
  if(pendingColumnSourceId===source.id){pendingColumnSourceId=null;$("columnPicker").hidden=true;}
  renderSources();setFileStatus();
  if(source.status==="error") setStatus(scanStatus,`File "${source.label}" chưa được dùng vì có lỗi dữ liệu. Xem thông báo trong thẻ file.`, "error");
  else setStatus(scanStatus,"Dữ liệu đã sẵn sàng. Bạn có thể nhập mã hoặc bật camera.","success");
  scheduleSave(source);
  perfNote(`Kiểm tra+lập chỉ mục "${source.label}"`, t0);
}

// Số dài ở định dạng General bị SheetJS hiển thị dạng "8.05178E+12" -> lấy lại giá trị thật để không mất mã vạch.
const SCI_NUMBER = /^-?\d(?:\.\d+)?E\+\d+$/i;
// Tên cột được coi là cột mã vạch (đã chuẩn hóa bằng normalizeHeader).
const BARCODE_HEADER = /barcode|mavach|ean13|ean8|upca|upce|^ean$|^eanupc/;
function barcodeIndexOf(headers) {
  let i = detectBarcodeColumn(headers);
  if (i === -1) i = headers.findIndex(h => BARCODE_HEADER.test(normalizeHeader(h)));
  return i;
}

// Đọc MỘT sheet: tự tìm hàng tiêu đề, trả về tiêu đề, các dòng dữ liệu và số dòng thật trong Excel.
// Dùng lại chính các mảng dòng của sheet_to_json (không sao chép) và chia lát để không chặn giao diện.
async function parseSheet(sheet) {
  if(!sheet || !sheet["!ref"]) return null;
  const startRow=XLSX.utils.decode_range(sheet["!ref"]).s.r;
  // blankrows:true để số dòng khớp đúng dòng thật trong Excel; dòng trống được lọc bên dưới.
  const table=XLSX.utils.sheet_to_json(sheet,{header:1,defval:"",raw:false,blankrows:true});
  if(!table.length) return null;
  // Ưu tiên hàng có tên cột giống mã hàng/barcode; nếu không có thì chọn hàng
  // trong 15 hàng đầu có nhiều ô được điền nhất để tránh hàng tiêu đề gộp/trống phía trên.
  const headerWords = /barcode|bar.?code|mã vạch|mã hàng|mã sp|mã sản phẩm|sku|item code|product code|ean|upc/i;
  const scanLimit = Math.min(table.length, 15);
  let headerRowIndex = 0, bestScore = -1;
  for (let r=0; r<scanLimit; r++) {
    const cells = table[r].map(v=>String(v??"").trim());
    const filled = cells.filter(Boolean).length;
    const hasCodeHeader = cells.some(v=>headerWords.test(v));
    const score = filled + (hasCodeHeader ? 1000 : 0);
    if (score > bestScore) { bestScore=score; headerRowIndex=r; }
  }
  const rawHeaders=table[headerRowIndex].map(v=>String(v??"").trim());
  if(!rawHeaders.some(Boolean)) return null;
  let width=rawHeaders.length;
  for (let r=headerRowIndex+1; r<table.length; r++) if (table[r].length>width) width=table[r].length;
  const headers=Array.from({length:width},(_,i)=>rawHeaders[i] || `Tiêu đề trống (cột ${i+1})`);

  let rawTable=null;   // chỉ đọc bản giá trị gốc khi thật sự gặp số dạng E+
  const rows=[], lines=[], slice=makeSlicer();
  for (let r=headerRowIndex+1; r<table.length; r++) {
    const row=table[r]; let filled=false;
    for (let i=0; i<width; i++) {
      let v=row[i];
      if (v===undefined || v===null) v="";
      else if (typeof v==="string") {
        if (v!=="" && SCI_NUMBER.test(v)) {
          if(!rawTable) rawTable=XLSX.utils.sheet_to_json(sheet,{header:1,defval:"",raw:true,blankrows:true});
          const n=rawTable[r]?.[i];
          if(typeof n==="number" && Number.isInteger(n) && Math.abs(n)<1e21) v=String(n);
        }
        if (!filled && v.trim()!=="") filled=true;
      } else filled=true;           // số/boolean: chuỗi tương ứng luôn khác rỗng
      row[i]=v;
    }
    if (filled) { rows.push(row); lines.push(startRow+r+1); }
    table[r]=null;                  // nhả sớm từng dòng không dùng
    await slice();
  }
  rawTable=null;
  if(!rows.length) return null;
  return {headers,rows,lines};
}

// Điểm tách riêng việc phân tích workbook: sau này có thể chuyển sang Web Worker mà không đụng logic khác.
async function parseWorkbook(buffer) {
  await yieldToMain();                                          // cho trình duyệt vẽ trạng thái "Đang đọc…" trước khi chạy lệnh nặng
  return XLSX.read(buffer,{type:"array",cellDates:false});
}
// Đọc file và giữ dữ liệu TỪNG sheet (chưa gộp) để người dùng chọn sheet sử dụng.
async function readWorkbook(file, buffer) {
  const t0 = performance.now();
  await loadLib("xlsx");
  buffer = buffer || await readBuffer(file);
  const workbook=await parseWorkbook(buffer);
  perfNote(`Phân tích Excel "${file.name}"`, t0);
  if(!workbook.SheetNames.length) throw new Error("File Excel không có sheet.");
  const sheetMeta=workbook.Workbook?.Sheets||[];
  const sheets=[];
  for (let idx=0; idx<workbook.SheetNames.length; idx++) {
    const name=workbook.SheetNames[idx];
    const parsed=await parseSheet(workbook.Sheets[name]);
    workbook.Sheets[name]=undefined;                            // sheet đã đọc xong: nhả đối tượng ô của SheetJS
    sheets.push({name,hidden:!!sheetMeta[idx]?.Hidden,parsed,rowCount:parsed?parsed.rows.length:0,hasBarcode:!!parsed&&barcodeIndexOf(parsed.headers)!==-1});
  }
  if(!sheets.some(s=>s.parsed)) throw new Error("Không có sheet nào chứa dữ liệu.");
  return sheets;
}
// Sheet được chọn sẵn khi mới tải file (người dùng có thể đổi trong thẻ file).
function defaultSheetSelection(sheets) {
  let pool=sheets.filter(s=>s.parsed);
  const visible=pool.filter(s=>!s.hidden);
  if(SKIP_HIDDEN_SHEETS && visible.length) pool=visible;
  const withCode=pool.filter(s=>s.hasBarcode);
  if(withCode.length) pool=withCode;
  if(!READ_ALL_SHEETS) pool=pool.slice(0,1);
  return pool.map(s=>s.name);
}
// Gộp các sheet được chọn thành một bảng: cột mã vạch của mọi sheet gộp chung một cột,
// các cột cùng tên cũng gộp chung; cột chỉ có ở một sheet được thêm vào cuối.
// Lượt 1 tính cột, lượt 2 tạo dòng đúng độ rộng ngay (không qua bản sao trung gian); chỉ một sheet thì dùng lại chính mảng dòng.
async function mergeSheets(sheets, selectedNames) {
  const t0 = performance.now();
  const chosen=sheets.filter(s=>s.parsed && selectedNames.includes(s.name));
  const headers=[], keyIndex=new Map(), maps=[];
  for (const {parsed} of chosen) {
    const bc=barcodeIndexOf(parsed.headers);
    const seen=new Map();
    maps.push(parsed.headers.map((h,i)=>{
      const isEmpty=h.startsWith("Tiêu đề trống");
      let key=i===bc?"__barcode":(isEmpty?`__empty${i}`:(normalizeHeader(h)||`__raw${h}`));
      const n=(seen.get(key)||0)+1; seen.set(key,n);
      if(n>1) key+=`#${n}`;             // hai cột trùng tên trong cùng sheet vẫn là hai cột riêng
      if(!keyIndex.has(key)){keyIndex.set(key,headers.length);headers.push(h);}
      return keyIndex.get(key);
    }));
  }
  const sheetCount=chosen.length;
  const addSheetCol=sheetCount>1;
  if(addSheetCol) headers.push("Tên sheet");
  const width=headers.length, rows=[], meta=[], slice=makeSlicer();
  for (let c=0; c<chosen.length; c++) {
    const {name,parsed}=chosen[c], colMap=maps[c];
    const identity=!addSheetCol && colMap.length===width && colMap.every((t,i)=>t===i);
    for (let k=0; k<parsed.rows.length; k++) {
      const src=parsed.rows[k];
      let out;
      if (identity) out=src;
      else { out=new Array(width).fill(""); for (let i=0;i<colMap.length;i++) out[colMap[i]]=src[i]; if(addSheetCol) out[width-1]=name; }
      rows.push(out); meta.push({sheet:name,line:parsed.lines[k]});
      await slice();
    }
  }
  perfNote("Gộp sheet", t0);
  return {headers,rows,meta,sheetCount};
}
// Gộp lại sau khi đổi sheet, giữ nguyên cột hiển thị và cột mã vạch đã chọn (theo tên cột).
// Dùng dữ liệu sheet đã đọc sẵn trong bộ nhớ: KHÔNG phân tích lại file Excel.
async function rebuildSource(source) {
  const token = source.buildId = (source.buildId | 0) + 1;
  const dc=Array.isArray(source.displayColumns)?source.displayColumns:source.headers.map((_,i)=>i);
  const hiddenNames=new Set(source.headers.filter((_,i)=>!dc.includes(i)));
  const prevBarcode=source.headers[source.barcodeIndex];
  const m=await mergeSheets(source.sheets,source.selectedSheets);
  if (token !== source.buildId) return;                         // người dùng đã đổi lựa chọn tiếp: bỏ kết quả cũ
  source.headers=m.headers;source.rows=m.rows;source.rowMeta=m.meta;source.sheetCount=m.sheetCount;
  source.displayColumns=source.headers.map((_,i)=>i).filter(i=>!hiddenNames.has(source.headers[i]));
  let idx=prevBarcode!==undefined?source.headers.indexOf(prevBarcode):-1;
  if(idx===-1) idx=detectBarcodeColumn(source.headers);
  if(idx===-1){
    source.status="pending";source.products=[];source.index=new Map();source.errors=[];
    renderSources();showColumnPicker(source);setFileStatus();
    setStatus(scanStatus,`Cần chọn lại cột mã vạch cho "${source.label}".`,"error");
    scheduleSave(source);
  } else await finalizeSource(source,idx);
}
function toggleSheet(source,name,checked) {
  const next=checked?[...new Set([...source.selectedSheets,name])]:source.selectedSheets.filter(n=>n!==name);
  if(!next.length){setStatus(scanStatus,"Cần chọn ít nhất một sheet.","error");renderSources();return;}
  source.selectedSheets=source.sheets.map(s=>s.name).filter(n=>next.includes(n));   // giữ thứ tự sheet trong file
  rebuildSource(source).catch(error=>setStatus(scanStatus,"Không áp dụng được lựa chọn sheet: "+(error.message||error),"error"));
}
async function fingerprint(file, buffer) {
  buffer = buffer || await readBuffer(file);
  if(window.crypto?.subtle){
    const hash=await crypto.subtle.digest("SHA-256",buffer);
    return [...new Uint8Array(hash)].map(b=>b.toString(16).padStart(2,"0")).join("");
  }
  // Fallback fingerprint is less strong, so only a preliminary duplicate warning.
  const bytes=new Uint8Array(buffer);let hash=2166136261;
  for(let i=0;i<bytes.length;i++){ hash=Math.imul(hash^bytes[i],16777619); if((i&0xFFFFF)===0xFFFFF) await yieldToMain(); }
  return `${file.size}-${(hash>>>0).toString(16)}`;
}
async function addFiles(files) {
  const chosen=[...files];
  if(!chosen.length)return;
  if(restoring){setStatus(fileStatus,"Đang khôi phục dữ liệu đã lưu, vui lòng đợi rồi chọn file.","error");fileInput.value="";return;}
  if(restoreBlocked){setStatus(fileStatus,"Chưa khôi phục được dữ liệu đã lưu. Hãy bấm “Thử lại” ở trên trước khi thêm file để không ghi đè dữ liệu cũ.","error");fileInput.value="";return;}
  loadLib("xlsx").catch(()=>{});    // bắt đầu tải thư viện Excel song song với việc đọc file
  if(dataSources.length+chosen.length>5){setStatus(fileStatus,`Bạn đang có ${dataSources.length} file. Chỉ được thêm tối đa 5 file; hãy chọn ${Math.max(0,5-dataSources.length)} file nữa hoặc xóa bớt file hiện có.`,"error");fileInput.value="";return;}
  const notes=[];   // thông báo từ chối file: giữ lại đến cuối để không bị dòng trạng thái chung ghi đè
  for(const file of chosen){
    const ext=file.name.split(".").pop().toLowerCase();
    if(!["xlsx","xls"].includes(ext)){notes.push(`"${file.name}" không phải file Excel .xlsx hoặc .xls.`);continue;}
    setStatus(fileStatus,`Đang kiểm tra file ${file.name}…`);
    let buffer, hash;
    try{buffer=await readBuffer(file);hash=await fingerprint(file,buffer);}catch(e){notes.push(`Không thể kiểm tra file ${file.name}: ${e.message}`);continue;}   // đọc file một lần, dùng cho cả kiểm tra trùng, phân tích và lưu
    const duplicate=dataSources.find(s=>s.fingerprint===hash);
    if(duplicate){
      const keep=window.confirm(`File "${file.name}" có nội dung giống file "${duplicate.file.name}".\n\nOK: vẫn giữ file này như một nguồn riêng.\nCancel: bỏ qua file trùng.`);
      if(!keep)continue;
    }
    const source={id:`s${Date.now()}_${Math.random().toString(36).slice(2,8)}`,file,label:file.name.replace(/\.(xlsx|xls)$/i,""),fingerprint:hash,status:"reading",headers:[],rows:[],rowMeta:[],sheetCount:0,sheets:[],selectedSheets:[],index:new Map(),products:[],barcodeIndex:-1,errors:[],blobSaved:false,saveState:"",buildId:0,buffer};
    dataSources.push(source);renderSources();
    try{
      source.sheets=await readWorkbook(file,buffer);source.selectedSheets=defaultSheetSelection(source.sheets);
      const parsed=await mergeSheets(source.sheets,source.selectedSheets);source.headers=parsed.headers;source.rows=parsed.rows;source.rowMeta=parsed.meta;source.sheetCount=parsed.sheetCount;source.displayColumns=source.headers.map((_,i)=>i);
      if(!source.headers.length) throw new Error("File không có tiêu đề cột.");
      const index=detectBarcodeColumn(source.headers);
      if(index===-1){source.status="pending";renderSources();showColumnPicker(source);setStatus(fileStatus,`Cần chọn cột mã vạch cho "${source.file.name}".`,"error");}
      else await finalizeSource(source,index);
      scheduleSave(source,true);      // tự động lưu ngay khi file đọc được (không cần bấm lưu)
      pwOnExcelUpload(source);        // [bổ sung] phân tích: chỉ trạng thái + số sheet, không gửi tên file hay nội dung
    }catch(error){
      if(error.name==="LibLoadError"){dataSources=dataSources.filter(s=>s!==source);notes.push(error.message+" Hãy kiểm tra mạng rồi chọn lại file.");continue;}   // chưa đọc được vì thiếu thư viện: không giữ thẻ lỗi
      source.status="error";source.errors=[error.message||"Không đọc được file Excel."];source.products=[];source.buffer=null;renderSources();setFileStatus();
    }
  }
  fileInput.value="";
  renderSources();setFileStatus();
  if(notes.length) setStatus(fileStatus,notes.join("\n")+(dataSources.length?"\n"+fileStatus.textContent:""),"error");
}
fileInput.addEventListener("change",()=>addFiles(fileInput.files));
$("confirmColumn").addEventListener("click",()=>{
  const source=dataSources.find(s=>s.id===pendingColumnSourceId);
  if(!source)return;
  finalizeSource(source,Number($("barcodeColumn").value));
});
function createField(header,value,priority=false,extra="") {
  const field=document.createElement("div");field.className=(priority?"priority-field":"field")+(extra?" "+extra:"");
  const dv=displayValue(value); if(dv.length>26 || (dv.length>=12 && !/\s/.test(dv))) field.classList.add("wide");   // giá trị dài/mã dài chiếm cả hàng để không bị ngắt
  const name=document.createElement("div");name.className="field-name";name.textContent=header;
  const val=document.createElement("div");val.className="field-value";val.textContent=displayValue(value);
  field.append(name,val);return field;
}
// Dựng một bản ghi đầy đủ (dùng cho cả bản ghi chính và các bản ghi trùng).
function buildRecordCard(source,product,query,opts={}) {
  const card=document.createElement("article");card.className="product-card";
  const isMain=dataSources[0]?.id===source.id;
  card.classList.add(isMain?"is-main":"is-extra");
  if(opts.extra) card.classList.add("dup-card");
  const head=document.createElement("div");head.className="pc-head";
  const role=document.createElement("span");role.className="role "+(isMain?"role-main":"role-extra");role.textContent=isMain?"File tổng":"File kèm theo";
  const src=document.createElement("div");src.className="pc-source";src.textContent=(source.label||source.file.name)+((source.selectedSheets||[]).length>1&&product.sheet?` › ${product.sheet}`:"");
  head.append(role,src);
  if(opts.extra){const tag=document.createElement("span");tag.className="chip dup-tag";tag.textContent=`Trùng · dòng ${product.line}`;head.append(tag);}
  else{const ok=document.createElement("span");ok.className="pc-ok";ok.textContent="✓";ok.setAttribute("aria-hidden","true");head.append(ok);}
  card.append(head);
  const visible=Array.isArray(source.displayColumns)?source.displayColumns:source.headers.map((_,i)=>i);
  if(opts.base){   // nêu rõ bản ghi trùng khác bản ghi chính ở cột nào (chỉ xét các cột đang hiển thị)
    const diffs=[];
    source.headers.forEach((h,i)=>{
      if(!visible.includes(i)) return;
      const a=displayValue(opts.base.values[i]).trim(), b=displayValue(product.values[i]).trim();
      if(a!==b) diffs.push(`${h||`Cột ${i+1}`}: ${a||"(trống)"} → ${b||"(trống)"}`);
    });
    const d=document.createElement("div");d.className="dup-diff";
    d.textContent=diffs.length?`Khác bản ghi chính (dòng ${opts.base.line}) ở: ${diffs.join("; ")}`:`Giống bản ghi chính (dòng ${opts.base.line}) ở các cột đang hiển thị`;
    card.append(d);
  }
  const nameIndex=source.headers.findIndex((h,i)=>visible.includes(i)&&classifyField(h)==="name");
  const title=document.createElement("h3");title.className="product-title";title.textContent=nameIndex>=0&&displayValue(product.values[nameIndex]).trim()?displayValue(product.values[nameIndex]):"Thông tin sản phẩm";card.append(title);
  const priorities=["price","oldPrice","discount","promotion","name"];
  const chosen=[];
  priorities.forEach(type=>source.headers.forEach((header,i)=>{
    if(visible.includes(i) && classifyField(header)===type && displayValue(product.values[i]).trim() && !chosen.some(x=>x.i===i)) chosen.push({i,header,type});
  }));
  const grid=document.createElement("div");grid.className="priority-grid";
  grid.append(createField("Mã vạch",query,true,"f-barcode wide"));
  chosen.forEach(item=>grid.append(createField(item.header,product.values[item.i],true,"f-"+item.type)));
  card.append(grid);
  const details=document.createElement("details");details.className="all-fields";details.open=true;
  const summary=document.createElement("summary");summary.textContent=`Các cột đã chọn (${visible.length}/${source.headers.length})`;details.append(summary);
  const fields=document.createElement("div");fields.className="field-list";
  source.headers.forEach((header,i)=>{if(visible.includes(i))fields.append(createField(header||`Tiêu đề trống (cột ${i+1})`,product.values[i]));});
  details.append(fields);card.append(details);
  const meta=document.createElement("div");meta.className="pc-meta";
  const chips=[`File: ${source.file.name}`];
  if(product.sheet&&(opts.extra||source.sheetCount>1)) chips.push(`Sheet: ${product.sheet}`);
  chips.push(`Dòng Excel: ${product.line}`);
  if(product.barcode&&product.barcode!==query) chips.push(`Mã trong file: ${product.barcode}`);
  chips.forEach(t=>{const c=document.createElement("span");c.className="chip";c.textContent=t;meta.append(c);});
  card.append(meta);return card;
}
// 1 thẻ cho mỗi (file, sheet). Mã còn ở dòng khác trong CÙNG file và sheet: có mục "Xem thêm bản ghi" hiện đủ các dòng đó.
function renderProductCard(source,product,query,others=[]) {
  const card=buildRecordCard(source,product,query);
  if(others.length){
    const dup=document.createElement("details");dup.className="dup-rows";
    const sm=document.createElement("summary");sm.textContent=`Xem thêm bản ghi (${others.length})`;dup.append(sm);
    const help=document.createElement("p");help.className="opt-help";help.textContent=`Mã này còn ${others.length} dòng khác trong sheet “${product.sheet||"—"}” của file “${source.file.name}”. Bản ghi chính đang hiển thị là dòng ${product.line}.`;dup.append(help);
    // Bản ghi trùng chỉ dựng khi người dùng bấm "Xem thêm bản ghi" (không tốn DOM cho phần đang đóng).
    dup.addEventListener("toggle",()=>{
      if(!dup.open||dup.dataset.built) return; dup.dataset.built="1";
      const frag=document.createDocumentFragment();
      others.forEach(o=>frag.append(buildRecordCard(source,o,query,{extra:true,base:product})));
      dup.append(frag);
    });
    card.append(dup);
  }
  return card;
}
function searchBarcode(value) {
  if (restoring) { setStatus(scanStatus, "Đang khôi phục dữ liệu đã lưu, vui lòng đợi giây lát…", ""); return; }
  const query = barcodeString(value);
  const readySources = dataSources.filter(source =>
    source.status === "ready" && Array.isArray(source.products)
  );

  if (!readySources.length && !gsReady()) {
    setStatus(scanStatus, "Hãy cập nhật giá mới nhất hoặc tải ít nhất một file Excel hợp lệ trước.", "error");
    return;
  }
  if (!query) {
    setStatus(scanStatus, "Vui lòng nhập hoặc quét mã vạch.", "error");
    return;
  }

  resultFields.replaceChildren();
  const matches = [];

  // Duyệt mọi dòng của mọi file; không dừng khi tìm thấy kết quả đầu tiên.
  const qkey = matchKey(query);
  // Google Sheets: mỗi sheet một nhóm kết quả (thẻ chính + các dòng trùng mã trong cùng sheet); hiển thị trước Excel.
  const gsHits = gsReady() ? gsData.sheets.map(sheet => { const a = sheet.index.get(qkey); return a && a.length ? { sheet, product: a[0], others: a.slice(1) } : null; }).filter(Boolean) : [];
  const missing = [];                               // sheet đã chọn nhưng không có mã này
  readySources.forEach(source => {
    const bySheet = new Map();
    (source.index?.get(qkey) || []).forEach(product => {
      const list = bySheet.get(product.sheet); if (list) list.push(product); else bySheet.set(product.sheet, [product]);
    });
    const sheetNames = source.selectedSheets?.length ? source.selectedSheets : [...new Set(source.products.map(p => p.sheet))];
    sheetNames.forEach(name => {
      const rows = bySheet.get(name);
      if (rows) matches.push({ source, product: rows[0], others: rows.slice(1) });   // 1 thẻ cho mỗi sheet
      else missing.push({ source, sheet: name });
    });
  });

  if (!matches.length && !gsHits.length) {
    result.hidden = true;
    const notReady = dataSources.filter(source => source.status !== "ready");
    let message = `Không tìm thấy mã vạch "${query}" trong ${[readySources.length ? readySources.length + " file Excel" : "", gsReady() ? gsData.sheets.length + " sheet Google Sheets" : ""].filter(Boolean).join(" và ")}.`;
    if (notReady.length) {
      message += "\nChưa tìm trong: " + notReady.map(source =>
        `${source.file.name} (${source.status})`
      ).join("; ");
    }
    setStatus(scanStatus, message, "error");
    pwOnSearch(false, 0);           // [bổ sung] chỉ gửi found/số kết quả/cách tìm, KHÔNG gửi mã vạch
    return;
  }

  const frag = document.createDocumentFragment();
  gsHits.forEach(h => frag.append(buildGsGroupCard(h, query)));
  matches.forEach(({ source, product, others }) => frag.append(renderProductCard(source, product, query, others)));
  resultFields.append(frag);
  if (missing.length) {
    const note = document.createElement("div"); note.className = "result-note";
    note.textContent = "Không có mã này ở: " + missing.map(m => (m.source.label || m.source.file.name) + ((m.source.selectedSheets || []).length > 1 ? ` › Sheet ${m.sheet}` : "")).join("; ") + ".";
    resultFields.prepend(note);
  }

  const foundIds = new Set(matches.map(match => match.source.id));
  const sourceCount = foundIds.size + (gsHits.length ? 1 : 0);
  const gsTotal = gsHits.length, total = matches.length + gsTotal;
  const dupRows = matches.reduce((n, m) => n + m.others.length, 0) + gsHits.reduce((n, h) => n + h.others.length, 0);
  resultSummary.textContent = `Mã vạch ${query} · ${total} kết quả` + (gsTotal ? ` (${gsTotal} từ Google Sheets)` : "") + (readySources.length ? ` · có trong ${foundIds.size}/${readySources.length} file Excel` : "") + (dupRows ? ` · có thêm ${dupRows} bản ghi trùng trong cùng sheet (bấm “Xem thêm bản ghi”)` : "") + ".";
  result.hidden = false;
  pwOnSearch(true, total);          // [bổ sung] xem chú thích ở nhánh "không tìm thấy"
  setStatus(scanStatus,
    `Đã tìm thấy ${total} kết quả từ ${sourceCount} nguồn. Mỗi thẻ là một sheet.`,
    "success"
  );
  result.scrollIntoView({ behavior: "smooth", block: "start" });
}
$("searchButton").addEventListener("click",()=>searchBarcode(barcodeInput.value));
barcodeInput.addEventListener("keydown",event=>{if(event.key==="Enter")searchBarcode(barcodeInput.value);});
$("clearButton").addEventListener("click",()=>{
  barcodeInput.value="";result.hidden=true;resultFields.replaceChildren();
  setStatus(scanStatus,hasAnyData()?"Đã xóa kết quả. Bạn có thể tra cứu mã khác.":"Hãy cập nhật giá mới nhất hoặc tải file Excel hợp lệ trước.");
  barcodeInput.focus();
});

// ===================== CAMERA =====================
// Mỗi tầng chỉ làm MỘT việc, nên không chồng chéo nhau:
//  1) detectCamEnv()          nhận diện thiết bị/trình duyệt đúng một lần -> CAM_ENV
//  2) buildConstraintLadder() danh sách cấu hình mở camera, từ tốt nhất đến an toàn nhất
//  3) createReader()          bộ giải mã (định dạng mã, nhịp quét) theo CAM_ENV
//  4) openScanner()           thử lần lượt từng cấu hình tới khi mở được
//  5) pickBackLensId()/tuneTrack()  chọn ống kính chính (iOS), lấy nét/zoom; mọi lỗi đều bỏ qua
//  6) startCameraScan()/stopCamera()/freezeCurrentFrame() điều phối trạng thái bằng camState + sessionId
const SCAN_FORMATS = ["EAN_13","EAN_8","UPC_A","UPC_E","CODE_128","CODE_39","ITF"];  // thêm "QR_CODE", "CODE_93", "CODABAR" nếu cần
const FORMAT_CODE = {CODABAR:1,CODE_39:2,CODE_93:3,CODE_128:4,EAN_8:6,EAN_13:7,ITF:8,QR_CODE:11,UPC_A:14,UPC_E:15};  // dự phòng nếu thư viện không xuất enum
function detectCamEnv(){
  const ua = navigator.userAgent || "";
  const isIOS = /iPhone|iPad|iPod/.test(ua) || (/Macintosh/.test(ua) && navigator.maxTouchPoints > 1);
  const isAndroid = /Android/i.test(ua);
  const inApp = /FBAN|FBAV|FB_IAB|Instagram|Zalo|Line\/|MicroMessenger|Messenger|TikTok|Snapchat/i.test(ua);
  let tier = "high";
  if (isAndroid) {
    const mem = navigator.deviceMemory, cores = navigator.hardwareConcurrency;
    if (mem == null && cores == null) tier = "mid";                       // không biết cấu hình (thường là WebView): chọn mức vừa, không đoán "mạnh"
    else tier = ((mem ?? 4) <= 3 || (cores ?? 4) <= 4) ? "low" : ((mem ?? 4) >= 6 && (cores ?? 4) >= 8) ? "high" : "mid";
    if (inApp && tier === "high") tier = "mid";                           // trình duyệt nhúng: không mặc định 1080p
  }
  // delay: ms nghỉ giữa hai lần quét; tryHarder: cho phép chuyển sang quét kỹ nếu 2,5 giây chưa thấy mã
  const TUNING = {
    low:  {width:1280,height:720, delay:250,tryHarder:false},
    mid:  {width:1280,height:720, delay:150,tryHarder:true},
    high: {width:1920,height:1080,delay:100,tryHarder:true}
  };
  const tuning = Object.assign({}, TUNING[tier]);
  // iPhone: 720p để Safari chọn đúng camera chính; máy đủ mạnh nên quét dày hơn
  if (isIOS) Object.assign(tuning, {width:1280,height:720,delay:120,tryHarder:true});
  tuning.zoom = (isIOS || isAndroid) ? 1.5 : 1;     // chỉ áp dụng khi camera báo hỗ trợ zoom
  return {isIOS,isAndroid,inApp,tier,tuning};
}
const CAM_ENV = detectCamEnv();

function zxEnum(group, key, fallback){
  return window.ZXingBrowser?.[group]?.[key] ?? window.ZXing?.[group]?.[key] ?? fallback;
}
function buildHints(hard){
  const h = new Map();
  h.set(zxEnum("DecodeHintType","POSSIBLE_FORMATS",2), SCAN_FORMATS.map(f => zxEnum("BarcodeFormat", f, FORMAT_CODE[f])));
  if (hard) h.set(zxEnum("DecodeHintType","TRY_HARDER",3), true);
  return h;
}
function createReader(hard, delay){
  let r;
  try {
    r = new ZXingBrowser.BrowserMultiFormatReader(buildHints(hard), {delayBetweenScanAttempts:delay, delayBetweenScanSuccess:delay, tryPlayVideoTimeout:5000});
  } catch (error) {
    console.warn("Không tạo được bộ giải mã tối ưu, dùng mặc định:", error);
    r = new ZXingBrowser.BrowserMultiFormatReader();
  }
  // Bản thư viện cũ nhận số ms ở tham số thứ 2: đặt lại để vòng quét luôn có nhịp nghỉ.
  if (!(r.options && typeof r.options === "object") && "timeBetweenScansMillis" in r) {
    r.timeBetweenScansMillis = delay;
    try { r.timeBetweenDecodingAttempts = delay; } catch (error) {}
  }
  return r;
}
function buildConstraintLadder(preferredId){
  const t = CAM_ENV.tuning;
  const facing = {facingMode:{ideal:"environment"}};
  const video = (w, h, extra) => ({audio:false, video:Object.assign({width:{ideal:w}, height:{ideal:h}}, extra)});
  const ladder = [video(t.width, t.height, preferredId ? {deviceId:{exact:preferredId}} : facing)];
  if (preferredId) ladder.push(video(t.width, t.height, facing));
  if (t.width > 1280) ladder.push(video(1280, 720, facing));
  ladder.push({audio:false, video:facing});
  ladder.push({audio:false, video:true});
  return ladder;
}
function activeVideoTrack(){
  const stream = camera.srcObject;
  return stream?.getVideoTracks?.()[0] || null;
}

// Đồng bộ toàn bộ giao diện camera theo đúng một trạng thái duy nhất (camState).
function syncCameraUI(){
  const hasData = hasAnyData();
  const st = camState;
  $("startCamera").disabled = !hasData || st==="starting" || st==="live";
  $("stopCamera").disabled = st==="idle";
  cameraStage.hidden = st==="idle";
  camera.hidden = !(st==="starting" || st==="live");
  frozenFrame.hidden = st!=="frozen";
  $("viewfinder").hidden = st==="frozen";
  $("cameraFrameActions").hidden = st==="idle";
  $("lockFrame").hidden = st==="frozen";
  $("lockFrame").disabled = st!=="live";
  $("resumeCamera").hidden = st!=="frozen";
  $("resumeCamera").disabled = !hasData;

  const canFlash = st==="live" && torchSupported && !flashBusy;
  flashButton.disabled = !canFlash;
  flashButton.textContent = flashOn ? "💡" : "⚡";
  flashButton.style.background = flashOn ? "#b45309" : "";
  flashButton.setAttribute("aria-label", flashOn ? "Tắt đèn flash" : "Bật đèn flash");
  flashButton.title =
    st!=="live" ? "Đèn flash chỉ dùng khi camera đang quét" :
    !torchSupported ? "Thiết bị/trình duyệt này không hỗ trợ điều khiển đèn flash" :
    flashOn ? "Tắt đèn flash" : "Bật đèn flash";
}

// Giải phóng luồng camera. An toàn khi gọi nhiều lần.
function releaseCamera(){
  const c = controls; controls = null;
  const stream = camera.srcObject;
  try { c?.stop?.(); } catch (error) { console.warn("Dừng bộ giải mã:", error); }
  try { reader?.reset?.(); } catch (error) {}        // thư viện bản cũ không có controls: reset() dừng vòng quét
  try { stream?.getTracks?.().forEach(t=>{ if(t.readyState!=="ended") t.stop(); }); } catch (error) {}
  try { camera.pause(); } catch (error) {}
  camera.srcObject = null;
  flashOn = false; torchSupported = false; flashBusy = false;
}

function clearFrozen(){
  frozenFrame.width = 0; frozenFrame.height = 0;
}

// Dừng hoàn toàn. Không đụng tới file Excel và kết quả tra cứu hiện tại.
function stopCamera(message){
  const wasActive = camState !== "idle";
  sessionId++;                 // vô hiệu hóa mọi callback/tác vụ bất đồng bộ cũ
  releaseCamera();
  clearFrozen();
  reader = null;
  camState = "idle";
  syncCameraUI();
  if (typeof message === "string" && wasActive) setStatus(scanStatus, message);
}

function cameraErrorMessage(error){
  const n = error?.name || "";
  const denied = n==="NotAllowedError" || n==="SecurityError" || n==="PermissionDeniedError";
  if (CAM_ENV.inApp && (denied || n==="NotFoundError"))
    return "Bạn đang mở trang trong ứng dụng (Zalo, Facebook…) nên camera có thể bị chặn. Hãy mở trang bằng Safari hoặc Chrome rồi thử lại.";
  if (denied)
    return CAM_ENV.isIOS ? "Chưa có quyền camera. Vào Cài đặt > Safari > Camera, chọn Hỏi hoặc Cho phép, rồi tải lại trang."
         : CAM_ENV.isAndroid ? "Chưa có quyền camera. Nhấn biểu tượng ổ khóa cạnh thanh địa chỉ > Quyền > Camera > Cho phép, rồi tải lại trang."
         : "Bạn chưa cấp quyền camera. Hãy cho phép camera trong trình duyệt rồi thử lại.";
  if (n==="NotFoundError" || n==="DevicesNotFoundError" || n==="OverconstrainedError")
    return "Không tìm thấy camera phù hợp trên thiết bị.";
  if (n==="NotReadableError" || n==="TrackStartError" || n==="AbortError")
    return "Camera đang được ứng dụng khác sử dụng. Hãy đóng ứng dụng đó rồi thử lại.";
  return "Không thể mở camera: " + (error?.message || error);
}

// Thử lần lượt các cấu hình trong ladder cho tới khi mở được. Từ chối quyền thì dừng ngay.
async function openScanner(sid, r, onResult, preferredId){
  let lastError = null;
  for (const constraints of buildConstraintLadder(preferredId)) {
    if (sid !== sessionId) return false;
    try {
      const c = typeof r.decodeFromConstraints === "function"
        ? await r.decodeFromConstraints(constraints, camera, onResult)
        : await r.decodeFromVideoDevice(undefined, camera, onResult);
      controls = c;                     // ghi nhận ngay để releaseCamera() luôn dừng được
      return true;
    } catch (error) {
      lastError = error;
      releaseCamera();                  // dọn phần mở dở trước khi thử cấu hình kế tiếp
      const n = error?.name;
      if (n==="NotAllowedError" || n==="SecurityError" || n==="PermissionDeniedError") break;
    }
  }
  throw lastError || new Error("Không mở được camera.");
}

// iOS: Safari đôi khi chọn camera Ultra Wide/Tele (khó lấy nét gần). Trả về deviceId của camera chính, hoặc null.
async function pickBackLensId(track){
  try {
    if (!CAM_ENV.isIOS || !navigator.mediaDevices?.enumerateDevices || !/ultra|tele/i.test(track.label || "")) return null;
    const devs = (await navigator.mediaDevices.enumerateDevices()).filter(d => d.kind === "videoinput");
    const main = devs.find(d => /^back camera$/i.test(d.label))
              || devs.find(d => /^back (dual|triple)/i.test(d.label))
              || devs.find(d => /back/i.test(d.label) && !/ultra|tele/i.test(d.label));
    return main?.deviceId && main.deviceId !== track.getSettings?.().deviceId ? main.deviceId : null;
  } catch (error) { return null; }
}

// Lấy nét liên tục + zoom nhẹ nếu camera hỗ trợ. Từng thiết lập độc lập: lỗi cái nào bỏ qua cái đó.
async function tuneTrack(track){
  const caps = typeof track.getCapabilities === "function" ? track.getCapabilities() : {};
  const adv = [];
  if (Array.isArray(caps.focusMode) && caps.focusMode.includes("continuous")) adv.push({focusMode:"continuous"});
  if (caps.zoom && CAM_ENV.tuning.zoom > 1) {
    const min = caps.zoom.min ?? 1, max = caps.zoom.max ?? 1;
    const z = Math.min(max, Math.max(min, CAM_ENV.tuning.zoom));
    if (z > min) adv.push({zoom:z});
  }
  for (const c of adv) { try { await track.applyConstraints({advanced:[c]}); } catch (error) {} }
  return caps;
}

async function startCameraScan(){
  if (camState==="starting" || camState==="live") return;
  if (!hasAnyData()) { setStatus(scanStatus,"Hãy cập nhật giá mới nhất hoặc tải file Excel hợp lệ trước khi quét.","error"); return; }
  if (!window.isSecureContext || !navigator.mediaDevices?.getUserMedia) {
    setStatus(scanStatus, CAM_ENV.inApp ? "Trình duyệt trong ứng dụng (Zalo, Facebook…) không cho dùng camera. Hãy mở trang bằng Safari hoặc Chrome."
      : "Camera cần HTTPS và trình duyệt hỗ trợ. Hãy mở trang qua HTTPS; bạn vẫn có thể nhập mã thủ công.", "error"); return;
  }

  const sid = ++sessionId;
  clearFrozen();
  camState = "starting";
  syncCameraUI();
  setStatus(scanStatus, "Đang mở camera…");
  if (!window.ZXingBrowser) {                                   // thư viện camera chỉ tải khi người dùng bấm Quét mã
    setStatus(scanStatus, "Đang tải thư viện camera…");
    try { await loadLib("zxing"); }
    catch (error) { if (sid === sessionId) { stopCamera(); setStatus(scanStatus, error.message + " Bạn vẫn có thể nhập mã thủ công, hoặc bấm Quét mã để thử lại.", "error"); } return; }
    if (sid !== sessionId) return;
    setStatus(scanStatus, "Đang mở camera…");
  }

  // Nếu lần mở trước (đã bị dừng) vẫn đang chờ thư viện, đợi nó tự dọn xong rồi mới mở lại.
  if (pendingStart) {
    try { await pendingStart; } catch (error) {}
    if (sid !== sessionId) return;
  }
  releaseCamera();

  const job = (async () => {
    const t = CAM_ENV.tuning, t0 = Date.now();
    let handled = false, hard = false;
    const r = createReader(false, t.delay);
    reader = r;

    const onResult = (scanResult) => {
      if (sid !== sessionId || handled) return;                  // bỏ callback của phiên cũ và kết quả lặp
      if (!scanResult) {
        // Quét nhanh trước; sau ~2,5 giây chưa thấy mã thì chuyển sang quét kỹ (xoay, nhiều dòng) nếu máy đủ mạnh.
        if (t.tryHarder && !hard && Date.now() - t0 > 2500 && typeof r.setHints === "function") {
          hard = true;
          try { r.setHints(buildHints(true)); } catch (error) {}
        }
        return;
      }
      let code = "";
      try { code = barcodeString(scanResult.getText()); } catch (error) { return; }
      if (!code) return;
      handled = true;                                            // chỉ tra cứu đúng một lần
      lastScanned = code;
      stopCamera();                                              // dừng trước để không còn callback nào nữa
      barcodeInput.value = code;
      pwOnCameraScan("live");                                    // [bổ sung] phân tích: camera đã đọc được một mã (không gửi nội dung mã)
      searchBarcode(code);
    };

    try {
      await openScanner(sid, r, onResult, null);
      if (sid !== sessionId) { releaseCamera(); return; }        // đã dừng/khóa/đóng trong lúc khởi tạo
      let track = activeVideoTrack();
      if (!track || track.readyState !== "live") { const e = new Error("Camera không cung cấp luồng video."); e.name = "NotReadableError"; throw e; }

      const lensId = await pickBackLensId(track);                // chỉ iOS; null ở mọi trường hợp khác
      if (lensId && sid === sessionId) {
        releaseCamera();
        try { await openScanner(sid, r, onResult, lensId); }
        catch (error) { if (sid === sessionId) { releaseCamera(); await openScanner(sid, r, onResult, null); } }
        if (sid !== sessionId) { releaseCamera(); return; }
        track = activeVideoTrack();
        if (!track || track.readyState !== "live") { const e = new Error("Camera không cung cấp luồng video."); e.name = "NotReadableError"; throw e; }
      }

      const caps = await tuneTrack(track);
      if (sid !== sessionId) { releaseCamera(); return; }
      torchSupported = !!caps.torch;
      flashOn = false;
      camState = "live";
      syncCameraUI();
      setStatus(scanStatus, "Camera đang hoạt động. Đưa mã vạch vào khung; bấm 🔒 để khóa ảnh nếu cần."
        + (!torchSupported && CAM_ENV.isIOS ? " (iPhone/Safari không hỗ trợ bật đèn flash.)" : ""), "success");

      // Một số máy Android chỉ báo hỗ trợ đèn flash sau khi video chạy: kiểm tra lại một lần.
      if (!torchSupported && CAM_ENV.isAndroid) setTimeout(() => {
        if (sid !== sessionId || camState !== "live" || torchSupported) return;
        const tr = activeVideoTrack();
        const c2 = tr && typeof tr.getCapabilities === "function" ? tr.getCapabilities() : {};
        if (c2.torch) { torchSupported = true; syncCameraUI(); }
      }, 800);
    } catch (error) {
      if (sid !== sessionId) { releaseCamera(); return; }       // lỗi của phiên đã bị hủy: bỏ qua
      stopCamera();
      setStatus(scanStatus, cameraErrorMessage(error), "error");
    }
  })();

  pendingStart = job;
  await job;
  if (pendingStart === job) pendingStart = null;
}

async function setFlash(enabled, announce=true){
  const track = activeVideoTrack();
  if (camState!=="live" || !track || track.readyState!=="live" || !torchSupported || flashBusy) {
    if (camState!=="live") flashOn = false;
    syncCameraUI();
    return false;
  }
  const sid = sessionId;
  flashBusy = true; syncCameraUI();
  try {
    await track.applyConstraints({ advanced:[{ torch: !!enabled }] });
    if (sid !== sessionId) return false;
    flashOn = !!enabled;           // chỉ đổi trạng thái khi thao tác thực sự thành công
    if (announce) setStatus(scanStatus, flashOn ? "Đã bật đèn flash." : "Đã tắt đèn flash.", "success");
    return true;
  } catch (error) {
    if (sid === sessionId && announce) setStatus(scanStatus, "Không điều khiển được đèn flash trên camera này. Bạn vẫn có thể quét bình thường.", "");
    return false;
  } finally {
    flashBusy = false;
    syncCameraUI();
  }
}

// Giải mã ảnh tĩnh: chỉ MỘT đường giải mã, ưu tiên decodeFromCanvas (đồng bộ).
async function decodeStill(r, sid){
  let text = "";
  try {
    let res = null;
    if (typeof r.decodeFromCanvas === "function") {
      res = r.decodeFromCanvas(frozenFrame);
    } else if (typeof r.decodeFromImageElement === "function") {
      const img = new Image();
      img.src = frozenFrame.toDataURL("image/png");
      await new Promise((resolve,reject)=>{ img.onload = resolve; img.onerror = reject; });
      res = await r.decodeFromImageElement(img);
    }
    text = res?.getText?.() || "";
  } catch (error) {
    if (error?.name !== "NotFoundException") console.warn("Giải mã ảnh tĩnh:", error);
  }
  if (sid !== sessionId || camState !== "frozen") return;       // đã bấm Quét tiếp/Dừng: bỏ kết quả muộn
  const code = barcodeString(text);
  if (code) {
    lastScanned = code;
    barcodeInput.value = code;
    pwOnCameraScan("frozen");   // [bổ sung] phân tích: đọc được mã từ ảnh đã khóa
    searchBarcode(code);        // searchBarcode tự cập nhật scanStatus; ảnh khóa vẫn được giữ
  } else {
    setStatus(scanStatus, "Đã khóa ảnh nhưng chưa đọc được mã. Hãy chọn “Quét tiếp”, căn mã rõ hơn rồi khóa lại; bạn cũng có thể nhập mã thủ công.", "error");
  }
}

function freezeCurrentFrame(){
  if (camState !== "live") return;
  const w = camera.videoWidth, h = camera.videoHeight;
  if (camera.readyState < 2 || !w || !h) {
    setStatus(scanStatus, "Chưa có khung hình camera để khóa. Hãy đợi camera hiển thị hình ảnh.", "error");
    return;
  }
  try {
    frozenFrame.width = w; frozenFrame.height = h;               // đúng kích thước video
    const context = frozenFrame.getContext("2d", {willReadFrequently:true});
    if (!context) throw new Error("no-2d");
    context.drawImage(camera, 0, 0, w, h);
  } catch (error) {
    clearFrozen();
    setStatus(scanStatus, "Không chụp được khung hình. Hãy thử lại.", "error");
    return;                                                       // camera vẫn chạy bình thường
  }

  const sid = ++sessionId;                                        // dừng mọi callback giải mã liên tục
  let stillReader = reader;                                       // ảnh tĩnh chỉ giải mã một lần nên dùng chế độ quét kỹ
  try { stillReader = createReader(true, CAM_ENV.tuning.delay); } catch (error) {}
  releaseCamera();                                                // nhả camera + tắt flash, giữ nguyên frozenFrame
  camState = "frozen";
  syncCameraUI();
  setStatus(scanStatus, "Khung hình đã được khóa. Đang thử đọc mã vạch từ ảnh cố định…");
  decodeStill(stillReader, sid);
}

$("stopCamera").addEventListener("click", () => stopCamera("Camera đã dừng."));
$("startCamera").addEventListener("click", startCameraScan);
$("resumeCamera").addEventListener("click", startCameraScan);
$("lockFrame").addEventListener("click", freezeCurrentFrame);
flashButton.addEventListener("click", () => setFlash(!flashOn));
window.addEventListener("pagehide", () => { stopCamera(); flushPendingSaves(); });
document.addEventListener("visibilitychange", () => {
  if (document.hidden) flushPendingSaves();
  if (document.hidden && (camState==="live" || camState==="starting"))
    stopCamera("Camera đã dừng vì bạn rời khỏi trang. Bấm “Quét mã” để mở lại.");
});
$("clearAllButton").addEventListener("click", async () => {
  if (!dataSources.length || !window.confirm("Xóa tất cả file đã tải và dữ liệu đã lưu trên thiết bị này?")) return;
  stopCamera();
  dataSources.forEach(s => { clearTimeout(s.saveTimer); s.savePending = false; });
  dataSources = []; pendingColumnSourceId = null; $("columnPicker").hidden = true;
  result.hidden = true; resultFields.replaceChildren(); barcodeInput.value = "";
  renderSources(); setFileStatus();
  try { await clearSavedData(); flashStoreStatus("Đã xóa toàn bộ dữ liệu đã lưu.", "success"); }
  catch (error) { setStatus($("storeStatus"), `Không xóa được dữ liệu đã lưu: ${describeDbError(error)}`, "error"); }
  updateStorageNote();
});
window.addEventListener("pageshow", e => { if (e.persisted && !restoring && !dataSources.length) restoreSavedFiles().catch(() => {}); });   // quay lại từ bộ nhớ đệm trang (Safari)
// ===================== GIÁ MỚI NHẤT: GOOGLE SHEETS NHIỀU SHEET =====================
// Contract lấy từ Code.gs: GET ?action=manifest (danh sách sheet đã phát hành + cấu hình), GET ?action=chunk&v&key&from&n (dữ liệu từng lô),
// GET ?action=prices (chế độ cũ một bảng). Quản trị: POST gsDiscover / gsSave / gsPublish / gsUnlink / auto / status / login / logout.
// Mỗi sheet là một nguồn độc lập (tiêu đề, cột mã vạch, cột hiển thị riêng), KHÔNG gộp thành một bảng chung.
// Mô hình: gsData = { mode, version, updatedAt, origin, syncedAt, spreadsheetId, spreadsheetName, sheets: [sheet] }
//          sheet  = { key, spreadsheetId, sheetId, sheetName, order, hidden, headerRow, headers, barcodeColumn, displayColumns, rows, index }
// rows[i] có thêm 1 phần tử cuối = số dòng thật trong Google Sheet (chỉ số headers.length).
const fmtTime = t => { try { return t ? new Date(t).toLocaleString("vi-VN") : ""; } catch (e) { return ""; } };
const GS_CHUNK_ROWS = 2000;      // Code.gs cho phép tối đa 3000 dòng mỗi lô
const GS_NETWORK_ERR = /failed to fetch|load failed|networkerror|network request failed/i;
// Dựng chỉ mục barcode cho MỘT sheet theo cấu hình quản trị. Mã luôn là chuỗi; giữ MỌI bản ghi trùng mã.
async function buildGsSheet(rec) {
  const name = rec.sheetName || "Sheet", headers = rec.headers, rows = rec.rows;
  if (!Array.isArray(headers) || !headers.length) throw new Error(`Sheet “${name}”: thiếu tiêu đề cột.`);
  if (!Array.isArray(rows) || !rows.length) throw new Error(`Sheet “${name}”: không có dòng dữ liệu.`);
  const w = headers.length, bc = rec.barcodeColumn;
  if (!Number.isInteger(bc) || bc < 0 || bc >= w) throw new Error(`Sheet “${name}”: chưa có cột mã vạch hợp lệ.`);
  let disp = rec.displayColumns;
  if (!Array.isArray(disp)) disp = headers.map((_, i) => i);
  if (disp.some(i => !Number.isInteger(i) || i < 0 || i >= w)) throw new Error(`Sheet “${name}”: cột hiển thị không hợp lệ.`);
  const index = new Map(), slice = makeSlicer(); let noBarcode = 0;
  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    if (!Array.isArray(row) || row.length < w) throw new Error(`Sheet “${name}”: dòng dữ liệu thứ ${i + 1} sai cấu trúc.`);
    const code = barcodeString(row[bc]);
    if (!code) noBarcode++;
    else {
      const key = keyOfCode(code), line = rec.lineFromData ? (Number(row[w]) || i + 1) : i + 2;
      const p = { barcode: code, key, values: row, line, sheet: name }, a = index.get(key);
      if (a) a.push(p); else index.set(key, [p]);
    }
    await slice();
  }
  return { ...rec, displayColumns: disp, barcodeColumn: bc, rowCount: rows.length, index, noBarcode };
}
const gsSheetRecord = s => ({ id: "sheet:" + s.key, key: s.key, spreadsheetId: s.spreadsheetId || "", sheetId: s.sheetId == null ? null : s.sheetId, sheetName: s.sheetName, order: s.order || 0, hidden: !!s.hidden,
  rowCount: s.rows.length, headerRow: s.headerRow || 0, headers: s.headers, barcodeColumn: s.barcodeColumn, displayColumns: s.displayColumns, lineFromData: !!s.lineFromData, rows: s.rows });
const gsManifestRecord = d => ({ id: "manifest", mode: d.mode, version: d.version, updatedAt: d.updatedAt || "", origin: d.origin || "", syncedAt: d.syncedAt,
  spreadsheetId: d.spreadsheetId || "", spreadsheetName: d.spreadsheetName || "", schemaVersion: 1, keys: d.sheets.map(s => s.key) });
async function gsFromLegacy(rec) {     // bảng giá một sheet của bản trước (kho "prices")
  const bi = barcodeIndexOf(rec.headers);
  if (bi < 0) throw new Error("Dữ liệu giá chưa có cột mã vạch (tên cột nên chứa “Barcode” hoặc “Mã vạch”).");
  const sheet = await buildGsSheet({ key: "legacy", sheetName: "Giá mới nhất", order: 0, hidden: false, headerRow: 1, headers: rec.headers, rows: rec.rows, barcodeColumn: bi, displayColumns: null, lineFromData: false });
  return { mode: "legacy", version: rec.version, updatedAt: rec.updatedAt || "", origin: rec.origin || "", syncedAt: rec.syncedAt || Date.now(), spreadsheetId: "", spreadsheetName: "Bảng giá quản trị", sheets: [sheet] };
}
function showPriceStatus() {
  const el = $("priceStatus");
  if (!PRICE_API) { setStatus(el, "Chưa cấu hình nguồn giá (thiếu URL Apps Script ở biến PRICE_API_URL đầu file).", "warn"); return; }
  if (!gsData) { setStatus(el, "Chưa có giá mới nhất. Bấm nút phía trên để lấy từ quản trị (chỉ cần làm khi có cập nhật)."); return; }
  const lines = [`Đồng bộ lần cuối: ${fmtTime(gsData.syncedAt)} · phiên bản ${gsData.version}`];
  if (gsData.sheets.length > 1 || gsData.mode === "multi") gsData.sheets.forEach(s => lines.push(`• ${s.sheetName}: ${s.rows.length} dòng`));
  else lines.push(`${gsData.sheets[0].rows.length} dòng giá`);
  if (gsData.updatedAt) lines.push(`Dữ liệu cập nhật lúc ${fmtTime(gsData.updatedAt)}`);
  setStatus(el, lines.join("\n"), "success");
}
function announceGsReady() {
  if (gsReady() && !dataSources.some(s => s.status === "ready")) setStatus(scanStatus, "Dữ liệu mới nhất đã sẵn sàng. Bạn có thể nhập mã hoặc bật camera.", "success");
}
// Khôi phục bản đã đồng bộ gần nhất (dùng được khi mất mạng). Chỉ nhận bản đủ và nhất quán; bản dở dang bị bỏ qua.
async function loadGs() {
  if (!ENV.features.indexedDB) { showPriceStatus(); return; }
  try {
    let all = [], legacy = null;
    await dbEnqueue(() => idbTx([STORE_GS, STORE_PRICES], "readonly", tx => {
      tx.objectStore(STORE_GS).getAll().onsuccess = e => { all = e.target.result || []; };
      tx.objectStore(STORE_PRICES).get("current").onsuccess = e => { legacy = e.target.result || null; };
    }));
    const man = all.find(r => r.id === "manifest");
    let next = null;
    if (man && Array.isArray(man.keys) && man.keys.length) {
      const recs = man.keys.map(k => all.find(r => r.id === "sheet:" + k));
      if (recs.every(r => r && Array.isArray(r.rows) && r.rows.length === r.rowCount)) {
        const sheets = []; for (const r of recs) sheets.push(await buildGsSheet(r));
        next = { ...man, sheets };
      } else console.warn("Dữ liệu Google Sheets đã lưu không đầy đủ, bỏ qua.");
    } else if (legacy && Array.isArray(legacy.headers) && Array.isArray(legacy.rows) && legacy.rows.length) next = await gsFromLegacy(legacy);
    if (next && !gsData) gsData = next;
  } catch (error) { console.warn("Không khôi phục được dữ liệu Google Sheets đã lưu:", error); }
  showPriceStatus(); updateSearchAvailability(); announceGsReady();
}
async function gsApi(params, ms = 45000) {
  const ctl = new AbortController(), timer = setTimeout(() => ctl.abort(), ms);
  try {
    const url = PRICE_API + (PRICE_API.includes("?") ? "&" : "?") + new URLSearchParams({ ...params, t: Date.now() });
    const res = await fetch(url, { cache: "no-store", signal: ctl.signal });
    return await res.json().catch(() => { throw new Error("Phản hồi không hợp lệ từ máy chủ giá (kiểm tra URL và quyền truy cập “Bất kỳ ai”)."); });
  } finally { clearTimeout(timer); }
}
async function gsApiRetry(params) {      // lỗi mạng tạm thời: thử lại tối đa 3 lần
  let last;
  for (let t = 0; t < 3; t++) {
    try { return await gsApi(params); } catch (e) { last = e; await new Promise(r => setTimeout(r, 700 * (t + 1))); }
  }
  throw last;
}
function gsCheckManifest(man) {
  const bad = m => { throw new Error("Danh sách sheet từ máy chủ không hợp lệ" + (m ? ` (${m})` : "") + ". Hãy báo quản trị phát hành lại."); };
  if (!Array.isArray(man.sheets) || !man.sheets.length) bad("không có sheet nào");
  const keys = new Set();
  man.sheets.forEach(m => {
    if (!m || !/^s\d+$/.test(String(m.key)) || keys.has(m.key)) bad("khóa sheet");
    keys.add(m.key);
    if (!Array.isArray(m.headers) || !m.headers.length || m.keptColumns !== m.headers.length) bad(`tiêu đề sheet “${m.sheetName}”`);
    if (!Number.isInteger(m.rowCount) || m.rowCount < 1) bad(`số dòng sheet “${m.sheetName}”`);
    if (!Number.isInteger(m.barcodeColumn) || m.barcodeColumn < 0 || m.barcodeColumn >= m.headers.length) bad(`cột mã vạch sheet “${m.sheetName}”`);
    if (!Array.isArray(m.displayColumns) || m.displayColumns.some(i => !Number.isInteger(i) || i < 0 || i >= m.headers.length)) bad(`cột hiển thị sheet “${m.sheetName}”`);
  });
}
async function gsDownload(man, sheetsMeta, progress) {
  const out = [];
  for (let si = 0; si < sheetsMeta.length; si++) {
    const m = sheetsMeta[si], rows = [], need = m.headers.length + 1;
    while (rows.length < m.rowCount) {
      progress(`Đang tải sheet “${m.sheetName}” (${si + 1}/${sheetsMeta.length}): ${rows.length}/${m.rowCount} dòng…`);
      const j = await gsApiRetry({ action: "chunk", v: man.version, key: m.key, from: rows.length, n: GS_CHUNK_ROWS });
      if (!j.ok) { const e = new Error(j.error || "Máy chủ báo lỗi."); e.stale = !!j.stale; throw e; }
      if (String(j.version) !== String(man.version) || j.key !== m.key || j.from !== rows.length || j.total !== m.rowCount || !Array.isArray(j.rows)) throw new Error(`Dữ liệu sheet “${m.sheetName}” không khớp phiên bản hoặc vị trí lô.`);
      if (!j.rows.length) throw new Error(`Máy chủ trả lô trống cho sheet “${m.sheetName}”.`);
      for (const r of j.rows) { if (!Array.isArray(r) || r.length !== need) throw new Error(`Sheet “${m.sheetName}”: dòng dữ liệu sai số cột.`); rows.push(r); }
      await yieldToMain();
    }
    out.push({ ...m, spreadsheetId: m.spreadsheetId || man.spreadsheetId, rows, lineFromData: true });
  }
  return out;
}
// Một lượt đồng bộ: tải đủ -> kiểm tra -> dựng chỉ mục -> LƯU (một giao dịch) -> mới công nhận phiên bản. Lỗi ở bước nào thì bản cũ giữ nguyên.
async function gsSyncOnce() {
  const st = $("priceStatus");
  const prevGs = gsData;           // [bổ sung] bản đang dùng trước lượt đồng bộ này, để biết có thật sự là phiên bản mới không
  setStatus(st, "Đang kiểm tra phiên bản mới nhất…");
  const man = await gsApiRetry({ action: "manifest" });
  if (!man.ok) throw new Error(man.error || "Máy chủ báo lỗi.");
  let next;
  if (man.mode === "multi") {
    gsCheckManifest(man);
    if (gsData && gsData.mode === "multi" && String(gsData.version) === String(man.version)) {
      showPriceStatus(); setStatus(st, `Bạn đang dùng bản mới nhất (phiên bản ${man.version}).\n` + st.textContent, "success"); pwOnPriceCurrent(); return;
    }
    const metas = [...man.sheets].sort((a, b) => (a.order || 0) - (b.order || 0));
    const raw = await gsDownload(man, metas, msg => setStatus(st, msg));
    setStatus(st, "Đang kiểm tra dữ liệu và dựng chỉ mục tra cứu…");
    const sheets = []; for (const r of raw) sheets.push(await buildGsSheet(r));
    next = { mode: "multi", version: man.version, updatedAt: man.updatedAt || "", origin: man.origin || "", syncedAt: Date.now(), spreadsheetId: man.spreadsheetId || "", spreadsheetName: man.spreadsheetName || "", sheets };
  } else {                         // chế độ cũ: một bảng headers + rows
    const j = await gsApi({ action: "prices" }, 60000);
    if (!j.ok) throw new Error(j.error || "Máy chủ báo lỗi.");
    if (!Array.isArray(j.headers) || !j.headers.length || !Array.isArray(j.rows) || !j.rows.length) throw new Error("Nguồn giá của quản trị đang trống, giữ nguyên giá cũ.");
    setStatus(st, "Đang kiểm tra dữ liệu và dựng chỉ mục tra cứu…");
    next = await gsFromLegacy({ version: j.version, updatedAt: j.updatedAt, origin: j.origin, syncedAt: Date.now(), headers: j.headers, rows: j.rows });
  }
  let note = "";
  if (ENV.features.indexedDB) {
    try {
      await dbEnqueue(() => idbTx([STORE_GS], "readwrite", tx => {
        const os = tx.objectStore(STORE_GS); os.clear();
        next.sheets.forEach(s => os.put(gsSheetRecord(s))); os.put(gsManifestRecord(next));
      }));
    } catch (error) { throw new Error(`Đã tải đủ dữ liệu nhưng chưa lưu được vào thiết bị (${describeDbError(error)}). Giữ nguyên bản cũ.`); }
  } else note = "\nTrình duyệt này không lưu được dữ liệu: giá chỉ dùng trong phiên hiện tại.";
  gsData = next; showPriceStatus(); updateSearchAvailability(); announceGsReady();
  pwOnPriceSynced(prevGs, next, !!ENV.features.indexedDB);     // [bổ sung] chỉ chạy SAU KHI đã tải đủ, kiểm tra, lưu và công nhận phiên bản (không ném lỗi)
  if (note) setStatus(st, st.textContent + note, "success");
}
async function syncPrices() {
  if (gsSyncing) return;
  if (!PRICE_API) { showPriceStatus(); return; }
  gsSyncing = true; const btn = $("syncPrices"); btn.disabled = true;
  try {
    await gsLoadRun;
    for (let attempt = 0; ; attempt++) {
      try { await gsSyncOnce(); break; }
      catch (e) { if (e.stale && attempt === 0) { setStatus($("priceStatus"), "Quản trị vừa đăng dữ liệu mới, đang lấy lại từ đầu…"); continue; } throw e; }
    }
  } catch (error) {
    pwOnPriceError(error);          // [bổ sung] chỉ ghi nhận sự kiện phân tích; dữ liệu cũ giữ nguyên
    const msg = error.name === "AbortError" ? "Hết thời gian chờ máy chủ." : (GS_NETWORK_ERR.test(error.message || "") ? "Không kết nối được máy chủ giá (kiểm tra mạng)." : error.message);
    setStatus($("priceStatus"), `Không cập nhật được: ${msg}` + (gsReady() ? `\nVẫn tra cứu bằng bản đã lưu lúc ${fmtTime(gsData.syncedAt)} (phiên bản ${gsData.version}).` : ""), "error");
  } finally { gsSyncing = false; btn.disabled = false; }
}
// Thẻ kết quả Google Sheets: tái dùng buildRecordCard, đổi nhãn để không nhầm với "File tổng/File kèm theo".
function buildGsCard(sheet, p, query, opts = {}) {
  const pseudo = sheet._src || (sheet._src = { id: "gs:" + sheet.key, label: sheet.sheetName, file: { name: (gsData && gsData.spreadsheetName) || "Google Sheets" }, headers: sheet.headers, displayColumns: sheet.displayColumns, selectedSheets: [], sheetCount: 1 });
  const card = buildRecordCard(pseudo, p, query, opts);
  card.classList.remove("is-main", "is-extra"); card.classList.add("is-price");
  const role = card.querySelector(".role"); if (role) { role.className = "role role-price"; role.textContent = "Google Sheets"; }
  const src = card.querySelector(".pc-source"); if (src) src.textContent = sheet.sheetName + (pseudo.file.name && gsData && gsData.mode === "multi" ? " · " + pseudo.file.name : "");
  const meta = card.querySelector(".pc-meta");
  if (meta) {
    meta.replaceChildren();
    const chips = [`Sheet: ${sheet.sheetName}`, `Dòng: ${p.line}`];
    if (p.barcode && p.barcode !== query) chips.push(`Mã trong file: ${p.barcode}`);
    chips.push("Quản trị cập nhật: " + (fmtTime(gsData.updatedAt || gsData.syncedAt) || "—"));
    chips.forEach(t => { const c = document.createElement("span"); c.className = "chip"; c.textContent = t; meta.append(c); });
  }
  return card;
}
// 1 thẻ cho mỗi sheet; mã còn ở dòng khác trong CÙNG sheet có mục "Xem thêm bản ghi" (dựng khi người dùng mở).
function buildGsGroupCard(h, query) {
  const card = buildGsCard(h.sheet, h.product, query);
  if (h.others.length) {
    const dup = document.createElement("details"); dup.className = "dup-rows";
    const sm = document.createElement("summary"); sm.textContent = `Xem thêm bản ghi (${h.others.length})`; dup.append(sm);
    const help = document.createElement("p"); help.className = "opt-help"; help.textContent = `Mã này còn ${h.others.length} dòng khác trong sheet “${h.sheet.sheetName}”. Bản ghi chính đang hiển thị là dòng ${h.product.line}.`; dup.append(help);
    dup.addEventListener("toggle", () => {
      if (!dup.open || dup.dataset.built) return; dup.dataset.built = "1";
      const frag = document.createDocumentFragment();
      h.others.forEach(o => frag.append(buildGsCard(h.sheet, o, query, { extra: true, base: h.product })));
      dup.append(frag);
    });
    card.append(dup);
  }
  return card;
}
$("syncPrices").addEventListener("click", syncPrices);

// ===================== KHU VỰC QUẢN TRỊ GIÁ (NHIỀU SHEET) =====================
// Mật khẩu chỉ được kiểm tra trên Google Apps Script (Script Properties). Trang này chỉ giữ token phiên (sessionStorage), hết hạn sau 6 giờ.
const ADMIN_HTML = `
<div class="adm-grid">
  <section class="adm-sec" id="admLoginCard">
    <h3>Đăng nhập quản trị</h3>
    <input id="admPw" type="password" autocomplete="current-password" placeholder="Mật khẩu quản trị" aria-label="Mật khẩu quản trị">
    <button id="admLoginBtn" class="primary" type="button">Đăng nhập</button>
    <div id="admLoginSt" class="status" aria-live="polite"></div>
  </section>
  <div id="admPanel" class="adm-grid" hidden>
    <section class="adm-sec">
      <h3>Dữ liệu đang phát hành</h3>
      <div id="admInfo" class="status" aria-live="polite"></div>
      <p>Mở <a id="admSheetLink" target="_blank" rel="noopener">Google Sheet của máy chủ giá</a> (chứa các tab dữ liệu ẩn đã phát hành).</p>
      <button id="admLogout" class="light" type="button">Đăng xuất</button>
    </section>
    <section class="adm-sec">
      <h3>Google Spreadsheet nhiều sheet</h3>
      <p>Dán liên kết Google Spreadsheet nguồn. Phải chia sẻ quyền Xem cho tài khoản Google đã triển khai máy chủ giá. Mỗi sheet được cấu hình và phát hành độc lập.</p>
      <label class="adm-field">Liên kết hoặc ID Spreadsheet<input id="admUrl" type="text" inputmode="url" autocomplete="off" placeholder="https://docs.google.com/spreadsheets/d/…"></label>
      <button id="admDiscover" class="primary" type="button">Tải danh sách sheet</button>
      <div id="admDiscSt" class="status" aria-live="polite"></div>
      <div id="admSheets" hidden>
        <div class="gs-bar"><button id="admAll" class="light btn-sm" type="button">Chọn tất cả</button><button id="admNone" class="light btn-sm" type="button">Bỏ chọn tất cả</button></div>
        <div id="admList" class="gs-list"></div>
        <button id="admSave" class="light" type="button" style="width:100%;margin-top:12px">Lưu cấu hình</button>
        <button id="admPublish" class="green" type="button" style="width:100%;margin-top:10px">Lưu và phát hành cho người dùng</button>
      </div>
      <div id="admGsSt" class="status" aria-live="polite"></div>
    </section>
    <section class="adm-sec">
      <h3>Đồng bộ và kết nối</h3>
      <button id="admSyncNow" class="light" type="button" disabled>Phát hành lại từ cấu hình đã lưu</button>
      <label class="adm-field">Tự động phát hành lại
        <select id="admAuto"><option value="0">Tắt</option><option value="1">Mỗi 1 giờ</option><option value="6">Mỗi 6 giờ</option><option value="12">Mỗi 12 giờ</option><option value="24">Mỗi ngày</option></select>
      </label>
      <button id="admUnlink" class="light" type="button" disabled>Ngắt kết nối Spreadsheet</button>
      <div id="admLkSt" class="status" aria-live="polite"></div>
    </section>
    <section class="adm-sec">
      <details>
        <summary>Chế độ cũ: tải file Excel (một bảng duy nhất)</summary>
        <p>Thay TOÀN BỘ dữ liệu giá (kể cả dữ liệu nhiều sheet đang phát hành) bằng một bảng từ file Excel. Cần có cột “Barcode” hoặc “Mã vạch”. Giá cũ chỉ bị thay khi đăng thành công.</p>
        <label class="file-label" for="admFile">📁 Chọn file Excel giá</label>
        <input id="admFile" type="file" accept=".xlsx,.xls" aria-label="Chọn file Excel giá">
        <select id="admSheetSel" hidden aria-label="Chọn sheet"></select>
        <button id="admUpBtn" class="green" type="button" disabled style="width:100%;margin-top:10px">Đăng giá lên</button>
        <div id="admUpSt" class="status" aria-live="polite"></div>
      </details>
    </section>
  </div>
</div>`;
function initAdmin(root) {
  const A = id => root.querySelector("#" + id);
  const st = (id, m, t = "") => setStatus(A(id), m, t);
  const fmt = t => fmtTime(t) || "—";
  const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const colName = i => { let s = ""; for (i += 1; i > 0; i = Math.floor((i - 1) / 26)) s = String.fromCharCode(65 + (i - 1) % 26) + s; return s; };   // giống colLetter của Code.gs
  let token = ""; try { token = sessionStorage.getItem("adm") || ""; } catch (e) {}
  const save = t => { token = t; try { t ? sessionStorage.setItem("adm", t) : sessionStorage.removeItem("adm"); } catch (e) {} };
  function show(on) { A("admLoginCard").hidden = on; A("admPanel").hidden = !on; if (!on) save(""); }
  async function call(body) {
    if (!PRICE_API) throw new Error("Chưa dán URL Apps Script vào biến PRICE_API_URL ở đầu file.");
    let j;
    try {
      const r = await fetch(PRICE_API, { method: "POST", headers: { "Content-Type": "text/plain;charset=utf-8" }, body: JSON.stringify({ ...body, token }) });
      j = await r.json();
    } catch (e) { throw new Error("Không kết nối được máy chủ quản trị. Kiểm tra URL, mạng và quyền truy cập “Bất kỳ ai” của bản triển khai."); }
    if (!j.ok) {
      if (j.auth) { show(false); st("admLoginSt", j.error || "Phiên đăng nhập hết hạn, hãy đăng nhập lại.", "error"); }
      throw new Error(j.error || "Lỗi máy chủ.");
    }
    return j;
  }
  let lastStatus = null;
  function render(s) {
    lastStatus = s;
    const lines = [`Chế độ: ${s.mode === "multi" ? "nhiều sheet" : "một bảng"} · phiên bản ${s.version} · ${s.rows} dòng`, `Cập nhật: ${fmt(s.updatedAt)}`, `Nguồn: ${s.origin || "—"}`];
    const pub = s.gs && s.gs.published;
    if (s.mode === "multi" && pub) { lines.push(`Đã phát hành ${pub.sheets.length} sheet:`); pub.sheets.forEach(x => lines.push(`  • ${x.sheetName}: ${x.rowCount} dòng · ${x.columnCount} cột hiển thị/mã vạch`)); }
    if (s.gs && s.gs.src) lines.push(`Spreadsheet nguồn: ${s.gs.src.name} (đang chọn ${s.gs.selected} sheet)`); else lines.push("Chưa kết nối Spreadsheet nhiều sheet");
    if (s.auto) lines.push(`Tự phát hành lại: ${s.auto >= 24 ? "mỗi ngày" : "mỗi " + s.auto + " giờ"}`);
    if (s.autolog) lines.push(`Tự phát hành gần nhất: ${s.autolog}`);
    A("admInfo").textContent = lines.join("\n"); A("admInfo").className = "status";
    A("admSheetLink").href = s.sheetUrl || "#"; A("admAuto").value = String(s.auto || 0);
    const linked = !!(s.gs && s.gs.src); A("admSyncNow").disabled = A("admUnlink").disabled = !linked;
    if (linked && !A("admUrl").value) A("admUrl").value = "https://docs.google.com/spreadsheets/d/" + s.gs.src.id;
  }
  // ---- Đăng nhập / đăng xuất ----
  A("admLoginBtn").onclick = async () => {
    const b = A("admLoginBtn"); b.disabled = true; st("admLoginSt", "Đang đăng nhập…");
    try {
      const j = await call({ action: "login", password: A("admPw").value });
      save(j.token); A("admPw").value = ""; st("admLoginSt", ""); show(true); render(await call({ action: "status" }));
    } catch (e) { if (!A("admLoginCard").hidden) st("admLoginSt", e.message, "error"); else st("admInfo", e.message, "error"); }
    finally { b.disabled = false; }
  };
  A("admPw").onkeydown = e => { if (e.key === "Enter") A("admLoginBtn").click(); };
  A("admLogout").onclick = () => { call({ action: "logout" }).catch(() => {}); show(false); st("admLoginSt", "Đã đăng xuất."); };
  if (token) { show(true); call({ action: "status" }).then(render).catch(() => show(false)); }
  // ---- Cấu hình từng sheet ----
  let disc = null, cfg = {};
  const headersFor = (info, hr) => Array.from({ length: info.columnCount }, (_, i) => {
    const v = hr > 0 ? String((info.sample[hr - 1] || [])[i] ?? "").trim() : "";
    return v || "Cột " + colName(i);
  });
  function autoHeader(info) {     // dòng đầu tiên (trong 20 dòng xem trước) có đúng một tiêu đề giống mã vạch; không có thì xem như không có tiêu đề
    for (let r = 0; r < info.sample.length; r++) if (detectBarcodeColumn(info.sample[r].map(x => String(x ?? ""))) >= 0) return r + 1;
    return 0;
  }
  function initCfg(info) {
    const w = info.columnCount, all = Array.from({ length: w }, (_, i) => i);
    if (info.saved) {
      const s = info.saved;
      return { include: !!s.include, headerRow: s.headerRow | 0, barcodeColumn: Number.isInteger(s.barcodeColumn) ? s.barcodeColumn : -1, disp: new Set(Array.isArray(s.displayColumns) ? s.displayColumns.filter(i => i < w) : all), open: false };
    }
    const hr = autoHeader(info), bc = hr > 0 ? detectBarcodeColumn(headersFor(info, hr)) : -1;
    return { include: w > 0 && bc >= 0 && !info.hidden, headerRow: hr, barcodeColumn: bc, disp: new Set(all), open: false };   // sheet ẩn: mặc định không chọn (quản trị tự bật nếu cần)
  }
  function sheetCard(info) {
    const c = cfg[info.sheetId], w = info.columnCount, hdr = headersFor(info, c.headerRow), id = esc(info.sheetId);
    const warn = (info.changes || []).map(x => "⚠ Nguồn đã thay đổi: " + x.text);
    if (info.changes && info.changes.length) warn.push("Hãy kiểm tra cấu hình bên dưới rồi bấm “Lưu cấu hình” để xác nhận.");
    if (info.isNew) warn.push("Sheet mới, chưa từng được cấu hình.");
    if (!w) warn.push("Sheet đang trống, không thể phát hành.");
    else if (c.barcodeColumn < 0) warn.push("Không tìm thấy cột mã vạch. Hãy chọn thủ công hoặc bỏ sheet này khỏi tra cứu.");
    const hrOpts = [`<option value="0"${c.headerRow === 0 ? " selected" : ""}>Không có dòng tiêu đề</option>`].concat(info.sample.map((r, i) => {
      const t = r.map(x => String(x ?? "").trim()).filter(Boolean).slice(0, 3).join(", ").slice(0, 44);
      return `<option value="${i + 1}"${c.headerRow === i + 1 ? " selected" : ""}>Dòng ${i + 1}${t ? ": " + esc(t) : " (trống)"}</option>`;
    })).join("");
    const bcOpts = [`<option value="-1"${c.barcodeColumn < 0 ? " selected" : ""}>— Chưa chọn —</option>`].concat(hdr.map((h, i) => `<option value="${i}"${c.barcodeColumn === i ? " selected" : ""}>${colName(i)} · ${esc(h)}</option>`)).join("");
    const cols = hdr.map((h, i) => `<label class="gs-col"><input type="checkbox" data-f="col" data-i="${i}"${c.disp.has(i) ? " checked" : ""}><span>${colName(i)} · ${esc(h)}</span></label>`).join("");
    const rowsPrev = info.sample.slice(0, 8).map((r, ri) => `<tr${ri + 1 === c.headerRow ? ' class="hdr"' : ""}><td class="n">${ri + 1}</td>${Array.from({ length: w }, (_, i) => `<td${i === c.barcodeColumn ? ' class="bc"' : ""}>${esc(r[i] ?? "")}</td>`).join("")}</tr>`).join("");
    return `<div class="gs-card${c.include ? "" : " off"}" data-card="${id}">
      <div class="gs-top"><label><input type="checkbox" data-f="inc"${c.include ? " checked" : ""}${w ? "" : " disabled"}><span><span class="gs-name">${esc(info.name)}</span>
        <span class="gs-badges"><span class="gs-badge">Thứ tự ${info.index + 1}</span><span class="gs-badge${info.hidden ? " hid" : ""}">${info.hidden ? "Đang ẩn" : "Đang hiện"}</span><span class="gs-badge">${info.lastRow} dòng · ${w} cột</span>${w && c.barcodeColumn < 0 ? '<span class="gs-badge bad">Chưa có cột mã vạch</span>' : ""}</span></span></label></div>
      ${warn.length ? `<div class="gs-warn">${esc(warn.join("\n"))}</div>` : ""}
      ${w ? `<details data-sid="${id}"${c.open ? " open" : ""}><summary>Cấu hình sheet này</summary>
        <label class="gs-lab">Dòng tiêu đề<select data-f="hr">${hrOpts}</select></label>
        <label class="gs-lab">Cột mã vạch<select data-f="bc">${bcOpts}</select></label>
        <div class="gs-lab">Cột hiển thị cho người dùng (${c.disp.size}/${w})</div>
        <div class="gs-bar"><button type="button" class="light btn-sm" data-f="colAll">Chọn tất cả cột</button><button type="button" class="light btn-sm" data-f="colNone">Bỏ chọn tất cả cột</button></div>
        <div class="gs-cols">${cols}</div>
        <div class="gs-lab">Xem trước ${Math.min(8, info.sample.length)} dòng đầu</div><div class="gs-prev"><table>${rowsPrev}</table></div>
      </details>` : ""}</div>`;
  }
  const infoOf = sid => disc.sheets.find(s => String(s.sheetId) === String(sid));
  function redraw(sid) { const n = A("admList").querySelector(`[data-card="${CSS.escape(String(sid))}"]`); if (n) n.outerHTML = sheetCard(infoOf(sid)); }
  function drawAll() { A("admList").innerHTML = disc.sheets.map(sheetCard).join(""); A("admSheets").hidden = false; }
  async function discover() {
    const u = A("admUrl").value.trim(); if (!u) return st("admDiscSt", "Hãy dán liên kết Google Spreadsheet.", "error");
    const b = A("admDiscover"); b.disabled = true; st("admDiscSt", "Đang đọc danh sách sheet…");
    try {
      disc = await call({ action: "gsDiscover", url: u }); cfg = {};
      disc.sheets.forEach(s => { cfg[s.sheetId] = initCfg(s); });
      drawAll(); b.textContent = "Tải lại danh sách sheet";
      const miss = (disc.missing || []).map(m => m.sheetName || m.sheetId);
      st("admDiscSt", `“${disc.name}”: ${disc.sheets.length} sheet (kể cả sheet ẩn).` + (miss.length ? `\n⚠ Đã cấu hình nhưng không còn trong nguồn: ${miss.join(", ")}.` : ""), miss.length ? "warn" : "success");
    } catch (e) { st("admDiscSt", e.message, "error"); } finally { b.disabled = false; }
  }
  function validate() {
    if (!disc) return "Hãy tải danh sách sheet trước.";
    const on = disc.sheets.filter(s => cfg[s.sheetId].include);
    if (!on.length) return "Hãy chọn ít nhất một sheet để phát hành.";
    for (const s of on) {
      const c = cfg[s.sheetId];
      if (c.barcodeColumn < 0) return `Sheet “${s.name}”: chưa chọn cột mã vạch. Hãy chọn cột hoặc bỏ sheet khỏi tra cứu.`;
      if (!c.disp.size) return `Sheet “${s.name}”: chưa chọn cột hiển thị nào.`;
    }
    return "";
  }
  const payload = () => disc.sheets.map(s => {
    const c = cfg[s.sheetId], all = c.disp.size === s.columnCount;
    return { sheetId: s.sheetId, include: !!(c.include && s.columnCount), headerRow: c.headerRow, barcodeColumn: c.barcodeColumn, displayColumns: all ? null : [...c.disp].sort((a, b) => a - b) };
  });
  async function saveCfg() {
    const err = validate(); if (err) { st("admGsSt", err, "error"); return false; }
    st("admGsSt", "Đang lưu cấu hình…");
    render(await call({ action: "gsSave", url: disc.spreadsheetId, sheets: payload() }));
    return true;
  }
  A("admDiscover").onclick = discover;
  A("admAll").onclick = () => { if (!disc) return; disc.sheets.forEach(s => { if (s.columnCount) cfg[s.sheetId].include = true; }); drawAll(); };
  A("admNone").onclick = () => { if (!disc) return; disc.sheets.forEach(s => { cfg[s.sheetId].include = false; }); drawAll(); };
  const list = A("admList");
  list.addEventListener("toggle", e => { const d = e.target; if (d.matches && d.matches("details[data-sid]") && cfg[d.dataset.sid]) cfg[d.dataset.sid].open = d.open; }, true);
  list.addEventListener("change", e => {
    const card = e.target.closest("[data-card]"); if (!card) return;
    const sid = card.dataset.card, info = infoOf(sid), c = cfg[sid], f = e.target.dataset.f;
    if (f === "inc") c.include = e.target.checked;
    else if (f === "hr") { c.headerRow = Number(e.target.value) | 0; c.barcodeColumn = c.headerRow > 0 ? detectBarcodeColumn(headersFor(info, c.headerRow)) : -1; }   // đổi dòng tiêu đề: nhận diện lại cột mã vạch
    else if (f === "bc") c.barcodeColumn = Number(e.target.value);
    else if (f === "col") { const i = Number(e.target.dataset.i); e.target.checked ? c.disp.add(i) : c.disp.delete(i); }
    else return;
    redraw(sid);
  });
  list.addEventListener("click", e => {
    const b = e.target.closest("button[data-f]"); if (!b) return;
    const sid = b.closest("[data-card]").dataset.card, info = infoOf(sid), c = cfg[sid];
    if (b.dataset.f === "colAll") c.disp = new Set(Array.from({ length: info.columnCount }, (_, i) => i));
    else if (b.dataset.f === "colNone") c.disp = new Set();
    else return;
    redraw(sid);
  });
  A("admSave").onclick = async () => {
    const b = A("admSave"); b.disabled = true;
    try { if (await saveCfg()) { st("admGsSt", "Đã lưu cấu hình. Bấm “Lưu và phát hành” để người dùng nhận dữ liệu.", "success"); await discover(); } }
    catch (e) { st("admGsSt", e.message, "error"); } finally { b.disabled = false; }
  };
  A("admPublish").onclick = async () => {
    const err = validate(); if (err) return st("admGsSt", err, "error");
    const n = disc.sheets.filter(s => cfg[s.sheetId].include).length;
    if (!confirm(`Phát hành ${n} sheet cho người dùng? Bản đang phát hành chỉ bị thay khi TẤT CẢ sheet xử lý thành công.`)) return;
    const b = A("admPublish"), b2 = A("admSave"); b.disabled = b2.disabled = true;
    try {
      if (!(await saveCfg())) return;
      st("admGsSt", "Đang phát hành… có thể mất vài phút với dữ liệu lớn, vui lòng không đóng trang.");
      const s = await call({ action: "gsPublish" }); render(s);
      st("admGsSt", `Đã phát hành ${s.published.sheets} sheet · ${s.published.rows} dòng (phiên bản ${s.version}). Người dùng bấm “Cập nhật giá mới nhất” để nhận.`, "success");
      await discover().catch(() => {});
    } catch (e) { st("admGsSt", "Chưa phát hành được: " + e.message + "\nBản đang phát hành vẫn giữ nguyên.", "error"); }
    finally { b.disabled = b2.disabled = false; }
  };
  // ---- Đồng bộ lại / tự động / ngắt kết nối ----
  async function act(btn, body, ok) {
    btn.disabled = true; st("admLkSt", "Đang xử lý…"); let s;
    try { s = await call(body); st("admLkSt", typeof ok === "function" ? ok(s) : ok, "success"); } catch (e) { st("admLkSt", e.message, "error"); }
    finally { btn.disabled = false; if (s) render(s); }
  }
  A("admSyncNow").onclick = () => act(A("admSyncNow"), { action: "gsPublish" }, s => `Đã phát hành lại ${s.published.sheets} sheet · ${s.published.rows} dòng.`);
  A("admAuto").onchange = () => act(A("admAuto"), { action: "auto", hours: Number(A("admAuto").value) }, "Đã lưu chế độ tự phát hành.");
  A("admUnlink").onclick = () => { if (confirm("Ngắt kết nối Spreadsheet? Dữ liệu đang phát hành vẫn được giữ cho tới khi bạn thay.")) { disc = null; A("admSheets").hidden = true; act(A("admUnlink"), { action: "gsUnlink" }, "Đã ngắt kết nối."); } };
  // ---- Chế độ cũ: tải Excel thành một bảng (action "replace" của Code.gs) ----
  let wb = null, fname = "", data = null;
  const norm = x => String(x ?? "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/đ/g, "d").replace(/[^a-z0-9]/g, "");
  function parse() {
    data = null; A("admUpBtn").disabled = true;
    const sh = wb.Sheets[A("admSheetSel").value], opt = { header: 1, defval: "", blankrows: false };
    const t = XLSX.utils.sheet_to_json(sh, { ...opt, raw: false }); let raw = null, hi = 0, best = -1;
    if (!t.length) return st("admUpSt", "Sheet này trống.", "error");
    t.slice(0, 15).forEach((r, i) => { const c = r.map(v => String(v).trim()), sc = c.filter(Boolean).length + (c.some(v => /barcode|mã vạch|ma vach|ean|upc/i.test(v)) ? 1000 : 0); if (sc > best) { best = sc; hi = i; } });
    const w = Math.max(...t.slice(hi).map(r => r.length), 1);
    const headers = Array.from({ length: w }, (_, i) => String(t[hi][i] ?? "").trim() || `Cột ${i + 1}`);
    const rows = [];
    for (let r = hi + 1; r < t.length; r++) {
      const row = Array.from({ length: w }, (_, i) => {
        let v = String(t[r][i] ?? "");
        if (/^-?\d(\.\d+)?E\+\d+$/i.test(v)) { raw = raw || XLSX.utils.sheet_to_json(sh, { ...opt, raw: true }); const n = raw[r]?.[i]; if (typeof n === "number" && Number.isInteger(n)) v = String(n); }
        return v;
      });
      if (row.some(v => v.trim())) rows.push(row);
    }
    if (!headers.some(h => /barcode|mavach|ean|upc/.test(norm(h)))) return st("admUpSt", `Không thấy cột mã vạch. Tiêu đề đọc được: ${headers.join(", ")}. Đổi tên cột thành “Barcode” hoặc “Mã vạch” rồi chọn lại file.`, "error");
    if (!rows.length) return st("admUpSt", "Sheet không có dòng dữ liệu.", "error");
    data = { headers, rows }; A("admUpBtn").disabled = false; st("admUpSt", `Sẵn sàng đăng ${rows.length} dòng · ${w} cột.`, "success");
  }
  A("admFile").onchange = async e => {
    const f = e.target.files[0]; if (!f) return; fname = f.name; data = null; A("admUpBtn").disabled = true;
    try {
      st("admUpSt", "Đang đọc file…"); await loadLib("xlsx"); wb = XLSX.read(await readBuffer(f), { type: "array" });
      const sel = A("admSheetSel"); sel.replaceChildren(...wb.SheetNames.map(n => new Option(n, n))); sel.hidden = wb.SheetNames.length < 2; parse();
    } catch (err) { st("admUpSt", err.message || "Không đọc được file.", "error"); }
  };
  A("admSheetSel").onchange = () => { try { parse(); } catch (err) { st("admUpSt", err.message || "Không đọc được sheet.", "error"); } };
  A("admUpBtn").onclick = async () => {
    if (!data || !confirm(`Thay TOÀN BỘ dữ liệu giá (kể cả nhiều sheet đang phát hành) bằng ${data.rows.length} dòng từ “${fname}”?`)) return;
    const b = A("admUpBtn"), all = [data.headers, ...data.rows], N = 1500; b.disabled = true;
    try {
      for (let i = 0; i < all.length; i += N) {
        st("admUpSt", `Đang đăng lên… ${Math.min(i + N, all.length) - 1}/${all.length - 1} dòng`);
        render(await call({ action: "replace", first: i === 0, last: i + N >= all.length, origin: "Excel: " + fname, rows: all.slice(i, i + N) }));
      }
      st("admUpSt", `Đã đăng ${data.rows.length} dòng (chế độ một bảng). Người dùng bấm “Cập nhật giá mới nhất” để nhận.`, "success");
    } catch (err) { st("admUpSt", "Đăng chưa hoàn tất: " + err.message + " Giá đang phát hành vẫn giữ nguyên, hãy đăng lại.", "error"); }
    finally { b.disabled = !data; }
  };
}
// ===================== MENU HAMBURGER + PANEL =====================
// Mở rộng sau này: thêm một mục vào MENU_ITEMS và một mục tương ứng vào PANELS là đủ.
const MENU_ITEMS = [
  { id: "guide",   label: "Hướng dẫn",                     panel: "guide" },
  { id: "settings", label: "Cài đặt & thông báo",          panel: "settings" },
  { id: "ai",      label: "AI chuyển đổi file thông minh", panel: "ai" },
  { id: "admin",   label: "Quản trị giá",                  panel: "admin" },
  { id: "contact", label: "Liên hệ",                       panel: "contact" },
  { id: "donate",  label: "Donate",                        panel: "donate" }
];
// Cây hướng dẫn (dữ liệu thuần): thêm nhánh/lá bằng cách thêm phần tử; `content` là văn bản, dùng \n để xuống dòng.
// TODO: Phát triển hệ thống hướng dẫn dạng cây phân cấp.
const GUIDE_TREE = [{ id: "root", title: "Hướng dẫn sử dụng", children: [
  { id: "intro", title: "Giới thiệu ứng dụng", content:
`Ứng dụng giúp bạn tra cứu thông tin sản phẩm bằng mã vạch từ chính file Excel của mình.

Cách dùng nhanh:
1. Tải file Excel lên một lần.
2. Nhập mã vạch hoặc quét bằng camera.
3. Xem kết quả ngay.

• Tối đa 5 file Excel (.xlsx, .xls).
• Dữ liệu chỉ xử lý và lưu trên điện thoại của bạn, không gửi lên máy chủ.
• Lần sau mở lại web, dữ liệu tự khôi phục, không cần tải lại file.` },
  { id: "upload", title: "Tải dữ liệu Excel", content:
`1. Bấm “Chọn file Excel” và chọn file .xlsx hoặc .xls (chọn được nhiều file cùng lúc, tối đa 5 file).
2. Chờ thẻ file hiện “Hợp lệ”.
3. Ứng dụng tự lưu file vào thiết bị. Khi thẻ ghi “Đã lưu trên thiết bị”, lần sau bạn không cần tải lại.

• File đầu tiên là “File tổng”. Các file sau là “File kèm theo” (ví dụ file chương trình khuyến mãi).
• File có nhiều sheet: ứng dụng tự chọn sheet có cột mã vạch và bỏ qua sheet đang ẩn.
• Nếu file có nội dung giống file đã tải, ứng dụng sẽ hỏi bạn có muốn giữ không.
• Chỉ nhận file .xlsx và .xls.` },
  { id: "manage", title: "Quản lý nguồn dữ liệu", content:
`Bấm “Tùy chỉnh nguồn dữ liệu” trong thẻ của từng file để:

• Tên nguồn dữ liệu: đặt tên dễ nhớ, tên này hiện trên kết quả.
• Sheet sử dụng: tích các sheet muốn tra cứu (khi file có nhiều sheet).
• Cột chứa mã vạch: ứng dụng tự nhận. Nếu nhận sai hoặc báo “Cần chọn cột mã vạch”, hãy chọn lại cột đúng.
• Thông tin hiển thị khi tra cứu: tích các cột muốn xem. Dùng “Chọn tất cả” hoặc “Bỏ chọn tất cả” cho nhanh.

Bấm “Xóa” để bỏ một file. Bấm “Xóa tất cả file đã lưu” để xóa toàn bộ dữ liệu trên thiết bị.` },
  { id: "search", title: "Tra cứu barcode", content:
`1. Nhập hoặc dán mã vạch vào ô tìm kiếm.
2. Bấm “Tìm kiếm” (hoặc phím Enter).
3. Xem kết quả bên dưới.

Cách đọc kết quả:
• Mỗi thẻ là một sheet của một file, có nhãn “File tổng” hoặc “File kèm theo”, tên nguồn và dòng Excel.
• Cùng một mã có ở nhiều file thì hiện đủ thẻ của từng file.
• Mã xuất hiện ở nhiều dòng trong cùng một sheet: bấm “Xem thêm bản ghi” để xem các dòng còn lại.
• Dòng cảnh báo màu vàng cho biết sheet nào không có mã này.

Bấm “Xóa kết quả” để làm mới.` },
  { id: "camera", title: "Quét barcode bằng camera", content:
`1. Bấm “Quét mã” và cho phép dùng camera khi được hỏi.
2. Đưa mã vạch vào giữa khung 4 góc, giữ máy vững và đủ sáng. Quét được là camera tự dừng và hiện kết quả.

Các nút trên camera:
• ⚡ Bật/tắt đèn flash (nếu thiết bị hỗ trợ; iPhone/Safari không hỗ trợ).
• “✕ Dừng”: tắt camera.
• “🔒 Khóa khung hình”: chụp đứng hình rồi đọc mã từ ảnh. Bấm “▶ Quét tiếp” để quay lại camera.

Mẹo: tránh bóng và chói, giữ khoảng cách vừa đủ để mã rõ nét. Camera không mở được thì bạn vẫn nhập mã bằng tay.` },
  { id: "errors", title: "Xử lý lỗi thường gặp", content:
`Không mở được camera
→ Cho phép camera cho trình duyệt trong Cài đặt và đóng ứng dụng khác đang dùng camera. Nếu đang mở trong Zalo, Facebook hay Messenger, hãy mở liên kết bằng Chrome hoặc Safari. Lúc đó vẫn nhập mã bằng tay được.

Không tìm thấy mã
→ Kiểm tra mã nhập đã đúng chưa, đã chọn đúng sheet và đúng “Cột chứa mã vạch” chưa. Cũng có thể mã không có trong file.

File báo lỗi “thiếu mã vạch”
→ Dòng được nêu đang trống mã. Bổ sung mã trong Excel rồi tải lại, hoặc bỏ sheet không dùng ở “Sheet sử dụng”.

Mở lại web mất dữ liệu hoặc báo “Chưa lưu được”
→ Dữ liệu được lưu riêng theo từng trình duyệt trên từng thiết bị. Xóa dữ liệu trang web, dùng chế độ ẩn danh hoặc hết dung lượng sẽ làm mất dữ liệu. Hãy mở bằng đúng trình duyệt đã tải file và giữ lại file Excel gốc để tải lại khi cần. Trên iPhone, Safari có thể xóa dữ liệu nếu 7 ngày không mở web.

Báo không tải được thư viện
→ Kiểm tra kết nối mạng rồi bấm “Thử lại” hoặc thao tác lại.` }
] }];
const GUIDE_PLACEHOLDER = "Nội dung hướng dẫn đang được cập nhật";
function placeholderBlock(text) { const p = document.createElement("div"); p.className = "guide-content"; p.textContent = text; return p; }
function renderGuidePanel(body) {
  const content = placeholderBlock(GUIDE_PLACEHOLDER);
  let firstLeaf = null;
  const show = (node, scroll) => {
    content.replaceChildren();
    const has = typeof node.content === "string" && node.content.trim() !== "";
    const h = document.createElement("strong"); h.textContent = node.title;
    const t = document.createElement("div"); t.className = "guide-text"; t.textContent = has ? node.content : GUIDE_PLACEHOLDER;
    content.classList.toggle("has-text", has); content.append(h, t);
    if (scroll) content.scrollIntoView({ block: "nearest" });
  };
  const build = (nodes, level) => {
    const ul = document.createElement("ul");
    if (level === 0) { ul.className = "tree"; ul.setAttribute("role", "tree"); } else ul.setAttribute("role", "group");
    nodes.forEach(node => {
      const li = document.createElement("li"); li.setAttribute("role", "none");
      const btn = document.createElement("button"); btn.type = "button"; btn.className = "tree-node"; btn.setAttribute("role", "treeitem"); btn.textContent = node.title;
      if (node.children && node.children.length) {
        const sub = build(node.children, level + 1), open = level === 0;
        btn.setAttribute("aria-expanded", String(open)); sub.hidden = !open;
        btn.addEventListener("click", () => { const was = btn.getAttribute("aria-expanded") === "true"; btn.setAttribute("aria-expanded", String(!was)); sub.hidden = was; });
        li.append(btn, sub);
      } else {
        if (!firstLeaf) firstLeaf = { btn, node };
        btn.addEventListener("click", () => { body.querySelectorAll(".tree-node[aria-current]").forEach(n => n.removeAttribute("aria-current")); btn.setAttribute("aria-current", "true"); show(node, true); });
        li.append(btn);
      }
      ul.append(li);
    });
    return ul;
  };
  body.append(build(GUIDE_TREE, 0), content);
  if (firstLeaf) { firstLeaf.btn.setAttribute("aria-current", "true"); show(firstLeaf.node, false); }   // mở sẵn mục đầu tiên
}
const PANELS = {
  guide: { title: "Hướng dẫn", render: renderGuidePanel },
  settings: { title: "Cài đặt & thông báo", render(body) { pwRenderSettings(body); } },
  ai: { title: "AI chuyển đổi file thông minh", render(body) {
    // TODO: Phát triển AI chuyển đổi file thông minh.
    const b = document.createElement("div"); b.className = "badge-dev"; b.textContent = "ĐANG PHÁT TRIỂN";
    body.append(b, placeholderBlock("Tính năng đang được xây dựng nhằm hỗ trợ chuyển đổi và xử lý file thông minh."));
  } },
  admin: { title: "Quản trị giá", render(body) { body.innerHTML = ADMIN_HTML; initAdmin(body); } },
  contact: { title: "Liên hệ", render(body) {
    // TODO: Bổ sung thông tin Liên hệ chính thức.
    body.append(placeholderBlock("Contacts: khoi87261@gmail.com"));
  } },
  donate: { title: "Donate", render(body) {
    // TODO: Bổ sung phương thức Donate chính thức.
    body.append(placeholderBlock("STK: 5839101234; Bank: Techcombank; Tên: PHAM QUANG KHOI; Cảm ơn bạn đã ủng hộ <3"));
  } }
};
const menuButton = $("menuButton"), menuList = $("menuList");
const panelRoot = $("panelRoot"), panelBody = $("panelBody"), panelTitle = $("panelTitle"), panelClose = $("panelClose");
const panelCache = new Map(); let panelOpen = null, panelReturnFocus = null;
const isMenuOpen = () => menuList.classList.contains("open");
function buildMenu() {
  const frag = document.createDocumentFragment();
  MENU_ITEMS.forEach(item => {
    const b = document.createElement("button"); b.type = "button"; b.className = "menu-item"; b.setAttribute("role", "menuitem"); b.dataset.panel = item.panel; b.textContent = item.label; frag.append(b);
  });
  menuList.replaceChildren(frag);
}
function setMenu(open, focusFirst = false) {
  menuList.classList.toggle("open", open); menuList.setAttribute("aria-hidden", String(!open));
  menuButton.setAttribute("aria-expanded", String(open)); menuButton.setAttribute("aria-label", open ? "Đóng menu" : "Mở menu");
  if (open && focusFirst) menuList.querySelector(".menu-item")?.focus();
}
function openPanel(id, returnTo) {
  const def = PANELS[id]; if (!def) return;
  stopCamera();                                                   // phủ lớp lên trên: giải phóng camera để không chạy ngầm
  panelTitle.textContent = def.title;
  let node = panelCache.get(id);
  if (!node) { node = document.createElement("div"); def.render(node); panelCache.set(id, node); }
  panelBody.replaceChildren(node);
  panelReturnFocus = returnTo || document.activeElement; panelOpen = id;
  panelRoot.classList.add("open"); panelRoot.setAttribute("aria-hidden", "false"); document.documentElement.classList.add("no-scroll");
  panelClose.focus({ preventScroll: true });
}
function closePanel() {
  if (!panelOpen) return;
  panelOpen = null; panelRoot.classList.remove("open"); panelRoot.setAttribute("aria-hidden", "true"); document.documentElement.classList.remove("no-scroll");
  (panelReturnFocus && document.contains(panelReturnFocus) ? panelReturnFocus : menuButton).focus({ preventScroll: true });
}
menuButton.addEventListener("click", () => setMenu(!isMenuOpen()));
menuList.addEventListener("click", e => { const b = e.target.closest(".menu-item"); if (!b) return; setMenu(false); openPanel(b.dataset.panel, menuButton); });
panelRoot.addEventListener("click", e => { if (e.target.closest("[data-close],#panelClose")) closePanel(); });
document.addEventListener("pointerdown", e => { if (isMenuOpen() && !e.target.closest("#menuList,#menuButton")) setMenu(false); }, { passive: true });
document.addEventListener("keydown", e => {
  if (e.key === "Escape") { if (panelOpen) { closePanel(); e.preventDefault(); } else if (isMenuOpen()) { setMenu(false); menuButton.focus(); e.preventDefault(); } return; }
  if (panelOpen && e.key === "Tab") {                             // giữ phím Tab trong hộp thoại
    const f = [...panelRoot.querySelectorAll("button,[href],input,select,textarea,[tabindex]:not([tabindex='-1'])")].filter(x => !x.disabled && x.offsetParent !== null);
    if (!f.length) return; const first = f[0], last = f[f.length - 1];
    if (e.shiftKey && document.activeElement === first) { last.focus(); e.preventDefault(); } else if (!e.shiftKey && document.activeElement === last) { first.focus(); e.preventDefault(); }
    return;
  }
  if (isMenuOpen() && ["ArrowDown", "ArrowUp", "Home", "End"].includes(e.key)) {
    const items = [...menuList.querySelectorAll(".menu-item")], i = items.indexOf(document.activeElement);
    const next = e.key === "Home" ? 0 : e.key === "End" ? items.length - 1 : (i + (e.key === "ArrowDown" ? 1 : -1) + items.length) % items.length;
    items[next].focus(); e.preventDefault();
  }
});
// Thông báo môi trường: dựa trên TÍNH NĂNG thực tế; chỉ hiện khi đang ở trình duyệt nhúng VÀ có tính năng bị thiếu.
function showEnvNotice() {
  const f = ENV.features;
  if (!(ENV.inAppUA && (!f.camera || !f.indexedDB || !f.secure))) return;
  const el = $("envNotice");
  el.textContent = "Bạn đang mở trang trong một ứng dụng khác (Zalo, Facebook, Messenger…) nên camera hoặc việc lưu dữ liệu có thể bị giới hạn. Nếu gặp lỗi, hãy mở liên kết này bằng Chrome hoặc Safari.";
  if (navigator.clipboard && navigator.clipboard.writeText) {
    const b = document.createElement("button"); b.type = "button"; b.className = "light btn-sm"; b.textContent = "Sao chép liên kết";
    b.addEventListener("click", () => navigator.clipboard.writeText(location.href).then(() => { b.textContent = "Đã sao chép"; }, () => { b.textContent = "Không sao chép được"; }));
    el.append(document.createElement("br"), b);
  }
  el.hidden = false;
}
// ===================== BỔ SUNG: GA4 · THÔNG BÁO GIÁ MỚI · TRÌNH DUYỆT NHÚNG · THÊM VÀO MÀN HÌNH CHÍNH =====================
// Khối này chỉ BỔ SUNG. Code cũ chỉ gọi vào đây qua các hàm pw* (pwTrack, pwOnPriceSynced, pwOnPriceCurrent, pwOnPriceError,
// pwOnSearch, pwOnCameraScan, pwOnExcelUpload); tất cả tự bọc try/catch nên lỗi ở đây không làm hỏng tra cứu, camera, Excel hay đồng bộ giá.
// localStorage (khóa "pw.*") chỉ giữ các lựa chọn nhỏ: thông báo, đồng ý phân tích, đã hỏi trình duyệt nhúng/cài đặt, phiên bản giá đã báo.
// Dữ liệu giá và Excel vẫn nằm hoàn toàn trong IndexedDB như cũ.
const PW_CFG = Object.assign({ analyticsEnabled: true, ga4MeasurementId: "G-XXXXXXXXXX", requireAnalyticsConsent: true, recheckMinutes: 30, autoFirstSync: true },
  (window.PW_CONFIG && typeof window.PW_CONFIG === "object") ? window.PW_CONFIG : {});
const pwMem = new Map();          // dự phòng trong phiên khi localStorage bị chặn (chế độ riêng tư, trình duyệt nhúng)
const pwLS = {
  get(k) { try { const v = window.localStorage.getItem("pw." + k); if (v !== null) return v; } catch (e) {} return pwMem.has(k) ? pwMem.get(k) : null; },
  set(k, v) { pwMem.set(k, String(v)); try { window.localStorage.setItem("pw." + k, String(v)); } catch (e) {} },
  del(k) { pwMem.delete(k); try { window.localStorage.removeItem("pw." + k); } catch (e) {} }
};
const pwSessMem = new Map();      // như trên nhưng theo phiên (sessionStorage): dùng để chỉ hiện TỐI ĐA MỘT popup tự động mỗi phiên
const pwSS = {
  get(k) { try { const v = window.sessionStorage.getItem("pw." + k); if (v !== null) return v; } catch (e) {} return pwSessMem.has(k) ? pwSessMem.get(k) : null; },
  set(k, v) { pwSessMem.set(k, String(v)); try { window.sessionStorage.setItem("pw." + k, String(v)); } catch (e) {} }
};
const pwSid = Math.random().toString(36).slice(2) + Date.now().toString(36);      // mã của lần mở trang này
const pwEl = (tag, cls, text) => { const e = document.createElement(tag); if (cls) e.className = cls; if (text != null) e.textContent = text; return e; };
const pwBtn = (label, cls, onClick) => { const b = pwEl("button", cls, label); b.type = "button"; b.addEventListener("click", onClick); return b; };
let pwSeq = 0, pwEnv = null, pwInited = false, pwCamAt = 0;
const pwSync = { source: "manual" };          // "auto" chỉ khi lượt đồng bộ do kiểm tra tự động khởi chạy
const pwAuto = { busy: false, lastAt: 0 };

// ---------- Nhận diện môi trường (dùng lại ENV.inAppUA và CAM_ENV, bổ sung tên ứng dụng) ----------
function pwIsStandalone() {
  return safeFeature(() => navigator.standalone === true) ||
    safeFeature(() => window.matchMedia && (matchMedia("(display-mode: standalone)").matches || matchMedia("(display-mode: fullscreen)").matches || matchMedia("(display-mode: minimal-ui)").matches));
}
// reliable=true: nhận ra qua tên ứng dụng trong User Agent. reliable=false: chỉ suy đoán từ dấu hiệu WebView, nên lời nhắc dùng giọng "có vẻ".
function pwDetectInApp() {
  const ua = navigator.userAgent || "";
  const known = [
    ["Messenger", /FB_IAB\/MESSENGER|FBAN\/Messenger|MessengerForiOS|Orca-Android/i],
    ["Facebook", /FBAN|FBAV|FB_IAB|FBIOS/i],
    ["Instagram", /Instagram/i],
    ["Zalo", /Zalo/i],
    ["TikTok", /TikTok|musical_ly|BytedanceWebview|Bytedance/i],
    ["LINE", /\bLine\//i],
    ["WeChat", /MicroMessenger/i],
    ["Snapchat", /Snapchat/i],
    ["LinkedIn", /LinkedInApp/i],
    ["Pinterest", /Pinterest\//i],
    ["KakaoTalk", /KAKAOTALK/i]
  ];
  for (const [name, re] of known) if (re.test(ua)) return { isInApp: true, name, reliable: true };
  if (ENV.inAppUA) return { isInApp: true, name: "", reliable: true };            // regex gốc của ENV khớp nhưng không rõ tên ứng dụng
  if (pwIsStandalone()) return { isInApp: false, name: "", reliable: true };
  if (CAM_ENV.isAndroid && /;\s?wv\)/.test(ua)) return { isInApp: true, name: "", reliable: false };   // dấu hiệu Android WebView
  if (CAM_ENV.isIOS && !/Safari\//.test(ua) && !/CriOS|FxiOS|EdgiOS|OPiOS|GSA\//.test(ua)) return { isInApp: true, name: "", reliable: false };   // WKWebView thường không có "Safari/"
  return { isInApp: false, name: "", reliable: true };
}

// ---------- Google Analytics 4 ----------
// Chỉ tải gtag.js khi: đã có Measurement ID thật, không có tín hiệu "Không theo dõi", và người dùng đồng ý (nếu requireAnalyticsConsent).
// Chỉ gửi các sự kiện trong PW_EVENTS với tham số số/boolean/chuỗi ngắn. Không bao giờ gửi mã vạch, dữ liệu sản phẩm, tên file hay bảng giá.
const pwGa = { started: false, active: false, failed: false };
const PW_EVENTS = new Set(["page_view", "barcode_search", "barcode_scan_camera", "excel_upload", "excel_restore", "price_sync", "price_update_detected", "install_prompt_shown", "install_prompt_accepted", "notification_enabled"]);
function pwGaId() { const id = String(PW_CFG.ga4MeasurementId || "").trim(); return (/^G-[A-Z0-9]{6,}$/i.test(id) && !/^G-X+$/i.test(id)) ? id : ""; }
function pwGaConfigured() { return !!(PW_CFG.analyticsEnabled && pwGaId()); }
function pwPrivacySignal() { try { return navigator.globalPrivacyControl === true || navigator.doNotTrack === "1" || window.doNotTrack === "1" || navigator.msDoNotTrack === "1"; } catch (e) { return false; } }
function pwGaConsent() { return pwLS.get("analytics"); }            // "granted" | "denied" | null (chưa chọn)
function pwGaAllowed() {
  if (!pwGaConfigured() || pwPrivacySignal()) return false;
  const c = pwGaConsent();
  return PW_CFG.requireAnalyticsConsent ? c === "granted" : c !== "denied";
}
function pwGaClearCookies() {                                          // khi người dùng rút lại đồng ý: xóa cookie _ga* của trang này
  try {
    const names = document.cookie.split(";").map(c => c.split("=")[0].trim()).filter(n => /^_ga(_|$)/.test(n));
    const host = location.hostname, parts = host.split("."), domains = ["", host];
    for (let i = 1; i < parts.length - 1; i++) domains.push("." + parts.slice(i).join("."));
    names.forEach(n => domains.forEach(d => { document.cookie = n + "=; expires=Thu, 01 Jan 1970 00:00:00 GMT; path=/" + (d ? "; domain=" + d : ""); }));
  } catch (e) {}
}
function pwGaApply() {                                                 // đồng bộ GA4 với trạng thái cho phép hiện tại (gọi lại được nhiều lần)
  try {
    const id = pwGaId();
    if (pwGaAllowed()) {
      if (!pwGa.started) {
        pwGa.started = true;
        window["ga-disable-" + id] = false;
        window.dataLayer = window.dataLayer || [];
        if (typeof window.gtag !== "function") window.gtag = function () { window.dataLayer.push(arguments); };
        window.gtag("consent", "default", { analytics_storage: "granted", ad_storage: "denied", ad_user_data: "denied", ad_personalization: "denied" });
        window.gtag("js", new Date());
        window.gtag("config", id, { send_page_view: false, allow_google_signals: false, allow_ad_personalization_signals: false });
        const s = document.createElement("script");
        s.async = true; s.src = "https://www.googletagmanager.com/gtag/js?id=" + encodeURIComponent(id);
        s.onerror = () => { pwGa.failed = true; pwGa.active = false; };   // bị chặn/lỗi mạng: ứng dụng vẫn chạy bình thường
        document.head.appendChild(s);
        pwGa.active = true;
        pwTrack("page_view", { page_title: document.title, page_location: location.origin + location.pathname });   // bỏ query/hash khỏi địa chỉ
      } else if (!pwGa.failed) {
        window["ga-disable-" + id] = false;
        window.gtag("consent", "update", { analytics_storage: "granted" });
        pwGa.active = true;
      }
    } else if (pwGa.started) {
      window["ga-disable-" + id] = true;
      try { window.gtag("consent", "update", { analytics_storage: "denied" }); } catch (e) {}
      pwGa.active = false;
      pwGaClearCookies();
    }
  } catch (e) { pwGa.active = false; }
}
function pwTrack(name, params) {
  try {
    if (!pwGa.active || !PW_EVENTS.has(name) || typeof window.gtag !== "function") return;
    const p = {};
    if (params) Object.keys(params).forEach(k => {
      const v = params[k];
      if (typeof v === "boolean" || (typeof v === "number" && isFinite(v))) p[k] = v; else if (typeof v === "string") p[k] = v.slice(0, 100);
    });
    window.gtag("event", name, p);
  } catch (e) {}
}
// session_start do chính GA4 tự ghi nhận (tên sự kiện dành riêng), nên không gửi thủ công.

// ---------- Các hàm móc cho code cũ ----------
function pwEngaged() { const s = pwLS.get("engagedSid"); return !!s && s !== pwSid; }     // đã tra cứu thành công ở MỘT LẦN MỞ TRƯỚC (không hỏi cài đặt ngay lần đầu)
function pwOnSearch(found, total) {
  if (found && !pwLS.get("engagedSid")) pwLS.set("engagedSid", pwSid);
  const cam = Date.now() - pwCamAt < 3000; pwCamAt = 0;
  pwTrack("barcode_search", { found: !!found, result_count: total | 0, method: cam ? "camera" : "manual" });
}
function pwOnCameraScan(mode) { pwCamAt = Date.now(); pwTrack("barcode_scan_camera", { mode }); }
function pwOnExcelUpload(source) { pwTrack("excel_upload", { status: String(source && source.status || ""), sheet_count: (source && source.sheetCount) | 0 }); }
function pwOnPriceCurrent() { pwTrack("price_sync", { result: "current", source: pwSync.source }); }
function pwOnPriceError(error) {
  try {
    const m = String((error && error.message) || "");
    pwTrack("price_sync", { result: "error", source: pwSync.source, reason: (error && error.name === "AbortError") ? "timeout" : (GS_NETWORK_ERR.test(m) ? "network" : "other") });
  } catch (e) {}
}
// Gọi SAU KHI dữ liệu mới đã tải đủ, kiểm tra, dựng chỉ mục, lưu IndexedDB và được công nhận (gsData = next).
function pwOnPriceSynced(prev, next, persisted) {
  try {
    const changed = !!prev && String(prev.version) !== String(next.version);      // lần đầu (prev rỗng) chỉ là thiết lập dữ liệu ban đầu: không báo
    pwTrack("price_sync", { result: changed ? "updated" : (prev ? "same_version" : "initial"), source: pwSync.source });
    if (persisted) pwAskPersistQuietly();                                         // dữ liệu đã lưu xong: nhờ trình duyệt giữ lâu dài
    if (!changed) return;
    pwTrack("price_update_detected", { source: pwSync.source });
    if (!persisted) return;                                                       // chưa lưu được vào thiết bị: không báo là "đã cập nhật"
    pwNotifyPriceUpdate(next);
  } catch (e) {}
}

// Dùng lại requestPersistence() của code cũ để nhờ trình duyệt không dọn dữ liệu đã lưu. Bỏ qua Firefox vì ở đó lệnh này hiện hộp thoại hỏi người dùng;
// Chrome/Safari thường tự quyết định mà không hỏi. Không ảnh hưởng gì nếu bị từ chối.
function pwAskPersistQuietly() {
  try { if (persistState !== "granted" && !/Firefox|FxiOS/i.test(navigator.userAgent || "")) requestPersistence(); } catch (e) {}
}

// ---------- Thông báo giá mới ----------
// Tắt/bật lưu ở localStorage: pw.notifPage ("off" = tắt thông báo trong trang, mặc định bật) và pw.notifSys ("on" = dùng thông báo trình duyệt).
// Thông báo hệ thống chỉ chạy khi trang đang mở (Notification API); KHÔNG có thông báo nền khi đã đóng trang (chưa có Push/Service Worker/backend).
function pwNotifPref() { return { inPage: pwLS.get("notifPage") !== "off", system: pwLS.get("notifSys") === "on" }; }
function pwPerm() { try { return (typeof Notification !== "undefined") ? Notification.permission : "unsupported"; } catch (e) { return "unsupported"; } }
const pwNotifProbe = { v: null };
// Trang có thể tạo thông báo hệ thống không? Android Chrome có Notification nhưng constructor ném TypeError (chỉ cho ServiceWorker), iOS Safari không có Notification.
function pwSystemNotifSupported() {
  if (pwNotifProbe.v !== null) return pwNotifProbe.v;
  let ok = false, cache = true;
  try {
    if (typeof Notification === "undefined" || typeof Notification.requestPermission !== "function") ok = false;
    else if (Notification.permission === "granted") { ok = true; cache = false; }     // không thử được mà không hiện thông báo thật; lỗi (nếu có) xử lý lúc hiển thị
    else { try { const n = new Notification(" "); try { n.close(); } catch (e) {} ok = true; } catch (e) { ok = !(e && e.name === "TypeError"); } }   // chưa có quyền nên không hiện gì
  } catch (e) { ok = false; }
  if (cache) pwNotifProbe.v = ok;
  return ok;
}
// Chỉ gọi từ thao tác bấm của người dùng (hộp kiểm trong Cài đặt). Không bao giờ tự xin quyền khi tải trang.
async function pwEnableSystemNotif() {
  if (!pwSystemNotifSupported()) { pwLS.set("notifSys", "off"); return "unsupported"; }
  let perm = pwPerm();
  if (perm === "default") {
    perm = await new Promise(res => {
      let done = false; const fin = p => { if (!done) { done = true; res(p); } };
      try { const r = Notification.requestPermission(fin); if (r && typeof r.then === "function") r.then(fin, () => fin("default")); } catch (e) { fin("default"); }
    });
  }
  if (perm === "granted") { pwLS.set("notifSys", "on"); pwTrack("notification_enabled", { mode: "system" }); return "granted"; }
  pwLS.set("notifSys", "off");
  return perm === "denied" ? "denied" : "dismissed";
}
function pwShowSystemNotif(title, body) {
  try {
    if (pwPerm() !== "granted") return false;
    const n = new Notification(title, { body, tag: "pw-price-update" });
    n.onclick = () => { try { window.focus(); n.close(); } catch (e) {} };
    return true;
  } catch (e) { return false; }                      // ví dụ Android Chrome: "Illegal constructor" -> dùng thông báo trong trang
}
function pwToast(title, detail) {
  try {
    let root = document.getElementById("pwToastRoot");
    if (!root) { root = pwEl("div", "pw-toast-root"); root.id = "pwToastRoot"; root.setAttribute("aria-live", "polite"); document.body.appendChild(root); }
    const t = pwEl("div", "pw-toast"); t.setAttribute("role", "status");
    const body = pwEl("div", "pw-toast-body"); body.append(pwEl("strong", "", title));
    if (detail) body.append(pwEl("span", "", detail));
    const x = pwBtn("✕", "pw-toast-x", () => { clearTimeout(pwToastTimer); t.remove(); }); x.setAttribute("aria-label", "Đóng thông báo");
    t.append(body, x); root.replaceChildren(t);
    clearTimeout(pwToastTimer); pwToastTimer = setTimeout(() => { try { t.remove(); } catch (e) {} }, 10000);
  } catch (e) {}
}
function pwNotifyPriceUpdate(next) {
  const v = String(next.version);
  if (pwLS.get("lastNotifiedVersion") === v) return;                              // không báo trùng cùng một phiên bản
  pwLS.set("lastNotifiedVersion", v);
  const pref = pwNotifPref();
  if (!pref.inPage && !pref.system) return;                                       // người dùng đã tắt thông báo
  const rows = next.sheets.reduce((n, s) => n + s.rows.length, 0);
  const detail = next.mode === "multi" ? `Bản mới: ${next.sheets.length} sheet · ${rows.toLocaleString("vi-VN")} dòng.` : `Bản mới: ${rows.toLocaleString("vi-VN")} dòng.`;
  if (pref.system && pwShowSystemNotif("Barcode Scanner", "Đã có bảng giá mới. Dữ liệu giá đã được cập nhật. " + detail)) return;
  pwToast("Đã có bảng giá mới", "Dữ liệu giá đã được cập nhật. " + detail);
}

// ---------- Tự động kiểm tra giá mới ----------
// Dùng lại gsApi (xem phiên bản) và syncPrices/gsSyncOnce (tải, kiểm tra, lưu). Chỉ chạy khi thiết bị đã từng đồng bộ giá (gsData có sẵn) và máy chủ ở chế độ nhiều sheet,
// vì chỉ chế độ này có "version" trong manifest để so sánh nhẹ; chế độ một bảng (cũ) bắt buộc tải cả bảng nên vẫn dùng nút bấm tay.
async function pwAutoCheck() {
  if (pwAuto.busy || gsSyncing || !PRICE_API) return;
  pwAuto.busy = true;
  try {
    for (let i = 0; i < 30 && restoring; i++) await new Promise(r => setTimeout(r, 500));   // đợi khôi phục Excel xong (tối đa ~15 giây), tránh chồng việc nặng
    await gsLoadRun;
    if (gsSyncing || navigator.onLine === false) return;
    if (!gsData) { await pwFirstSync(); return; }                                 // chưa có bảng giá trên thiết bị này
    pwAuto.lastAt = Date.now();
    const man = await gsApi({ action: "manifest" }, 20000);                       // một lần gọi nhẹ, không thử lại: lỗi mạng thì bỏ qua im lặng
    if (!man || man.ok !== true || man.version == null) return;
    const serverMulti = man.mode === "multi", localMulti = gsData.mode === "multi";
    if (!serverMulti && !localMulti) return;                                      // chế độ một bảng: không so sánh nhẹ được
    if (serverMulti === localMulti && String(man.version) === String(gsData.version)) { pwTrack("price_sync", { result: "current", source: "auto" }); return; }   // không đổi: im lặng
    pwSync.source = "auto";
    await syncPrices();                                                           // cơ chế sẵn có: có khóa chống chạy chồng, giữ bản cũ nếu lỗi
  } catch (e) { /* mất mạng/API lỗi: im lặng, giữ nguyên dữ liệu cũ */ }
  finally { pwSync.source = "manual"; pwAuto.busy = false; }
}
// Thiết bị CHƯA có bảng giá (lần đầu dùng, hoặc bản trên Màn hình chính của iPhone vốn có bộ nhớ riêng): tự tải MỘT lần để người dùng khỏi phải bấm nút.
// Chỉ chạy khi: autoFirstSync bật; lưu được vào IndexedDB (nếu không, mỗi lần mở lại phải tải cả bảng); không phải trình duyệt nhúng; không bật "Tiết kiệm dữ liệu";
// chưa có file Excel dùng được (người chỉ dùng Excel không bị thêm nguồn ngoài ý muốn); và lần thử trước (nếu lỗi) đã cách đây hơn 6 giờ.
// Dùng lại syncPrices() nên có khóa chống chạy chồng; lần đầu không phát thông báo "có giá mới" (xử lý ở pwOnPriceSynced).
async function pwFirstSync() {
  if (!PW_CFG.autoFirstSync || !ENV.features.indexedDB || (pwEnv && pwEnv.isInApp)) return;
  if (safeFeature(() => navigator.connection && navigator.connection.saveData)) return;
  if (dataSources.some(s => s.status === "ready")) return;
  const last = Number(pwLS.get("firstSyncFailAt")) || 0;
  if (last && Date.now() - last < 6 * 3600e3) return;
  pwAuto.lastAt = Date.now();
  pwSync.source = "auto";
  await syncPrices();
  if (gsData) pwLS.del("firstSyncFailAt"); else pwLS.set("firstSyncFailAt", Date.now());
}
function pwScheduleAutoCheck() { if (PRICE_API) setTimeout(() => { pwAutoCheck(); }, 2500); }
function pwOnVisible() {
  try {
    const mins = Number(PW_CFG.recheckMinutes) || 0;
    if (!document.hidden && mins > 0 && pwAuto.lastAt && Date.now() - pwAuto.lastAt > mins * 60000) pwAutoCheck();
  } catch (e) {}
}

// ---------- Cài đặt ứng dụng (thêm vào Màn hình chính) ----------
// Không có manifest/service worker nên KHÔNG hứa PWA đầy đủ: chỉ dùng sự kiện beforeinstallprompt nếu trình duyệt tự phát ra, còn lại là hướng dẫn thủ công.
const pwInst = { deferred: null, installed: false };
function pwInstState() { try { return JSON.parse(pwLS.get("install") || "{}") || {}; } catch (e) { return {}; } }
function pwInstSave(s) { pwLS.set("install", JSON.stringify(s)); }
function pwInstMarkDone(how) {                                                 // nhớ vĩnh viễn: đã thêm/cài rồi, không hỏi lại
  try { const s = pwInstState(); if (s.done) return; s.done = true; s.how = how; s.doneAt = Date.now(); pwInstSave(s); } catch (e) {}
}
// Chỉ ĐANG CHẠY như ứng dụng độc lập mới là bằng chứng chắc chắn. Lối tắt tạo từ trình duyệt (không có manifest) vẫn mở thành tab thường nên không nhận diện được;
// khi đó chỉ hỏi người dùng đúng một lần. Android: trình duyệt và ứng dụng cùng bộ nhớ nên một lần nhận diện là tab thường cũng biết; iPhone: bộ nhớ riêng nên bản Màn hình chính tự nhận diện, còn Safari thì hỏi một lần.
function pwInstDetect() {
  try {
    const running = safeFeature(() => navigator.standalone === true) || safeFeature(() => window.matchMedia && matchMedia("(display-mode: standalone)").matches);
    if (running) pwInstMarkDone("standalone");
    else if (String(document.referrer || "").indexOf("android-app://") === 0) pwInstMarkDone("app");
  } catch (e) {}
}
// Không tự hỏi nữa khi: đã cài/đã báo đã thêm, đã xem hướng dẫn, đã tự hiện 2 lần, hoặc đang trong 14 ngày sau khi bấm "Để sau".
function pwInstSnoozed() { const s = pwInstState(); return !!s.done || !!s.guided || (s.shown | 0) >= 2 || (!!s.snoozeAt && Date.now() - s.snoozeAt < 14 * 864e5); }
function pwInstallMode() {                                                     // "native" | "ios" | "manual" | null (không có cơ chế phù hợp)
  if (pwInst.installed || pwIsStandalone() || (pwEnv && pwEnv.isInApp)) return null;
  if (pwInst.deferred) return "native";
  const ua = navigator.userAgent || "";
  if (CAM_ENV.isIOS) return (/Safari\//.test(ua) && !/CriOS|FxiOS|EdgiOS|OPiOS|GSA\//.test(ua)) ? "ios" : null;
  if (CAM_ENV.isAndroid) return "manual";
  return null;
}
function pwOnBeforeInstall(e) {
  try {
    if (pwInst.installed || pwIsStandalone() || (pwEnv && pwEnv.isInApp) || pwInstState().done) return;   // không dùng thì để trình duyệt tự xử lý
    e.preventDefault(); pwInst.deferred = e;                                   // lưu sự kiện thật để gọi khi người dùng bấm "Cài đặt"
  } catch (er) {}
}
function pwOnInstalled() {
  try {
    pwInst.installed = true; pwInst.deferred = null;
    pwInstMarkDone("installed");
    if (pwCur && pwCur.id === "install") pwCur.api.close("installed");
    pwSyncControls();
  } catch (e) {}
}

// ---------- Hàng đợi popup: tại một thời điểm chỉ hiện MỘT thẻ; ẩn tạm khi camera/menu/panel đang dùng ----------
let pwCur = null, pwTimer = null, pwToastTimer = null;
const pwQueue = [];
function pwRoot() {
  let r = document.getElementById("pwPopupRoot");
  if (!r) { r = pwEl("div", "pw-popup-root"); r.id = "pwPopupRoot"; document.body.appendChild(r); }
  return r;
}
function pwMakeCard(icon, title, closeLabel, onClose) {
  const card = pwEl("section", "pw-card"); card.setAttribute("role", "dialog"); card.setAttribute("aria-modal", "false");
  const tid = "pwTitle" + (++pwSeq); card.setAttribute("aria-labelledby", tid);
  const x = pwBtn("✕", "pw-x", onClose); x.setAttribute("aria-label", closeLabel);
  const head = pwEl("div", "pw-head"), ic = pwEl("span", "pw-ico", icon), h = pwEl("h2", "pw-title", title);
  ic.setAttribute("aria-hidden", "true"); h.id = tid;
  head.append(ic, h); card.append(x, head);
  return card;
}
async function pwCopy(text) {
  try { if (navigator.clipboard && navigator.clipboard.writeText) { await navigator.clipboard.writeText(text); return true; } } catch (e) {}
  try {
    const ta = document.createElement("textarea"); ta.value = text; ta.setAttribute("readonly", ""); ta.style.cssText = "position:fixed;top:0;left:0;opacity:0;font-size:16px";
    document.body.appendChild(ta); ta.focus(); ta.select(); ta.setSelectionRange(0, text.length);
    const ok = !!(document.execCommand && document.execCommand("copy")); ta.remove(); return ok;
  } catch (e) { return false; }
}
// Android: thử mở Chrome bằng intent. Không biết được có mở thành công hay không, nên không bao giờ tuyên bố "đã mở".
function pwOpenChromeIntent() {
  try {
    const u = new URL(location.href), scheme = u.protocol.replace(":", "");
    if (scheme !== "http" && scheme !== "https") return;
    location.href = "intent://" + u.host + u.pathname + u.search + "#Intent;scheme=" + scheme + ";package=com.android.chrome;S.browser_fallback_url=" + encodeURIComponent(location.href) + ";end";
  } catch (e) {}
}
function pwBuildInApp(api) {
  const name = pwEnv.name;
  const title = name ? `Bạn đang mở trong ${name}` : (pwEnv.reliable ? "Bạn đang mở trong trình duyệt của ứng dụng khác" : "Có vẻ bạn đang mở trong trình duyệt của ứng dụng khác");
  const card = pwMakeCard("🌐", title, "Đóng và tiếp tục sử dụng", () => api.close("continue"));
  card.append(pwEl("p", "pw-text", "Trình duyệt tích hợp trong ứng dụng có thể hạn chế camera quét mã vạch và việc lưu dữ liệu Excel trên thiết bị. Để dùng đầy đủ, hãy mở trang bằng Chrome hoặc Safari."));
  const url = location.href, guide = pwEl("div", "pw-guide"); guide.hidden = true;
  const steps = pwEl("ol", "pw-steps");
  (CAM_ENV.isIOS
    ? ["Bấm biểu tượng ⋯ hoặc nút chia sẻ ở góc màn hình ứng dụng.", "Chọn “Mở bằng Safari” (hoặc “Open in Safari / Open in browser”).", "Nếu không thấy mục đó: sao chép liên kết bên dưới rồi dán vào Safari."]
    : ["Bấm biểu tượng ⋮ hoặc ⋯ ở góc trên của ứng dụng.", "Chọn “Mở bằng trình duyệt” (hoặc “Open in Chrome / Open in browser”).", "Nếu không thấy mục đó: sao chép liên kết bên dưới rồi dán vào Chrome."]
  ).forEach(t => steps.append(pwEl("li", "", t)));
  const input = pwEl("input", "pw-url"); input.type = "text"; input.readOnly = true; input.value = url; input.setAttribute("aria-label", "Liên kết của trang");
  input.addEventListener("focus", () => { try { input.select(); } catch (e) {} });
  const note = pwEl("div", "status"); note.style.marginTop = "10px"; note.setAttribute("aria-live", "polite");
  const copy = pwBtn("Sao chép liên kết", "light btn-sm", async () => {
    const ok = await pwCopy(url);
    setStatus(note, ok ? "Đã sao chép liên kết. Hãy dán vào thanh địa chỉ của Chrome hoặc Safari." : "Chưa sao chép tự động được. Hãy bấm giữ vào ô liên kết rồi chọn Sao chép.", ok ? "success" : "error");
  });
  copy.style.cssText = "width:100%;margin-top:10px";
  guide.append(steps, input, copy, note);
  const open = pwBtn("Mở bằng trình duyệt ngoài", "primary", () => {
    guide.hidden = false;
    if (CAM_ENV.isAndroid) { setStatus(note, "Đang thử mở bằng Chrome. Nếu màn hình không thay đổi, hãy làm theo hướng dẫn hoặc sao chép liên kết.", "warn"); pwOpenChromeIntent(); }
    else setStatus(note, "Trang web không thể tự mở Safari hay Chrome từ trong ứng dụng này. Hãy làm theo hướng dẫn hoặc sao chép liên kết.", "warn");
  });
  const later = pwBtn("Tiếp tục sử dụng", "light", () => api.close("continue"));
  const actions = pwEl("div", "pw-actions"); actions.append(open, later);
  card.append(actions, guide);
  return card;
}
function pwBuildConsent(api) {
  const card = pwMakeCard("📊", "Cho phép thống kê ẩn danh?", "Từ chối và đóng", () => api.close("dismiss"));
  card.append(pwEl("p", "pw-text", "Giúp chúng tôi biết những tính năng nào được dùng để cải thiện ứng dụng. Chúng tôi không gửi mã vạch, dữ liệu sản phẩm, file Excel hay nội dung bảng giá. Bạn có thể đổi ý bất cứ lúc nào trong Cài đặt."));
  const actions = pwEl("div", "pw-actions");
  actions.append(
    pwBtn("Đồng ý", "primary", () => { pwLS.set("analytics", "granted"); pwGaApply(); pwSyncControls(); api.close("accept"); }),
    pwBtn("Từ chối", "light", () => { pwLS.set("analytics", "denied"); pwGaApply(); pwSyncControls(); api.close("decline"); }));
  card.append(actions);
  return card;
}
function pwBuildInstall(api) {
  const mode = pwInstallMode(); if (!mode) return null;
  const platform = CAM_ENV.isIOS ? "ios" : CAM_ENV.isAndroid ? "android" : "desktop", native = mode === "native";
  const card = pwMakeCard("📲", native ? "Cài đặt ứng dụng" : "Thêm vào Màn hình chính?", "Để sau", () => api.close("dismiss"));
  card.append(pwEl("p", "pw-text", (native ? "Cài đặt để mở nhanh như một ứng dụng." : "Mở nhanh như ứng dụng, chỉ cần làm một lần.")
    + (mode === "ios" ? " Trên iPhone còn giúp Safari giữ dữ liệu đã lưu lâu hơn." : "")));
  let guide = null;
  if (!native) {
    guide = pwEl("div", "pw-guide"); guide.hidden = true;
    const steps = pwEl("ol", "pw-steps");
    (mode === "ios"
      ? ["Bấm nút Chia sẻ (hình vuông có mũi tên lên) trên thanh công cụ của Safari.", "Kéo xuống và chọn “Thêm vào MH chính” (Add to Home Screen).", "Bấm “Thêm”."]
      : ["Mở menu ⋮ của trình duyệt.", "Chọn “Thêm vào màn hình chính” (hoặc “Cài đặt ứng dụng” nếu có).", "Xác nhận để thêm."]
    ).forEach(t => steps.append(pwEl("li", "", t)));
    guide.append(steps);
    if (CAM_ENV.isIOS) guide.append(pwEl("p", "pw-text", "Bản trên Màn hình chính có bộ nhớ riêng." + ((PW_CFG.autoFirstSync && PRICE_API) ? " Bảng giá sẽ tự tải lại ở lần mở đầu tiên; file Excel cá nhân (nếu có) cần chọn lại một lần." : " Bảng giá và file Excel cần tải lại một lần.")));
    card.append(guide);
  }
  const main = pwEl("div", "pw-actions"), sub = pwEl("div", "pw-actions");
  let opened = false;
  if (native) main.append(pwBtn("Cài đặt", "primary", async () => {
    const ev = pwInst.deferred; pwInst.deferred = null;                          // sự kiện chỉ dùng được một lần
    if (!ev || typeof ev.prompt !== "function") { api.close("dismiss"); return; }
    try {
      await ev.prompt();
      const choice = await ev.userChoice;
      if (choice && choice.outcome === "accepted") {
        pwInstMarkDone("native");
        pwTrack("install_prompt_accepted", { mode: "native", platform });
        api.close("accept");
      } else api.close("dismiss");
    } catch (e) { api.close("dismiss"); }
  }));
  else {
    const primary = pwBtn("Xem hướng dẫn", "primary", () => {
      if (!opened) { opened = true; api.keep = true; guide.hidden = false; primary.textContent = "Đã hiểu"; return; }   // bấm lần 1: mở hướng dẫn ngay trong thẻ này (không thêm popup); đang đọc thì không tự đóng
      api.close("guided");                                                        // đã xem hướng dẫn: không tự hỏi lại nữa
    });
    main.append(primary);
  }
  sub.append(pwBtn("Đã thêm rồi", "light", () => api.close("user")), pwBtn("Để sau", "light", () => api.close("dismiss")));
  card.append(main, sub);
  sub.style.marginTop = "8px";
  api.info = { mode, platform };
  return card;
}
function pwItemInApp(force) {
  return { id: "inapp", priority: 1, force: !!force,
    canShow: () => !!(pwEnv && pwEnv.isInApp) && (force || !pwLS.get("inapp")),
    build: pwBuildInApp,
    onClose: reason => { if (!force) pwLS.set("inapp", reason === "continue" ? "continue" : "closed"); } };      // nhớ lựa chọn để không hỏi lại
}
function pwItemConsent() {
  return { id: "consent", priority: 2, noEsc: true,
    canShow: () => pwGaConfigured() && !pwPrivacySignal() && pwGaConsent() === null,
    build: pwBuildConsent,
    onClose: reason => { if (reason === "dismiss" && pwGaConsent() === null) { pwLS.set("analytics", "denied"); pwGaApply(); pwSyncControls(); } } };   // đóng bằng ✕ = không đồng ý
}
// Popup cài đặt chỉ tự hiện khi: chưa nhận diện/được báo là đã cài, chưa xem hướng dẫn, chưa hiện quá 2 lần, hết thời gian "Để sau" (14 ngày),
// và người dùng đã thật sự dùng ứng dụng (đã tra cứu thành công ở một lần mở trước). force=true: người dùng chủ động mở từ Cài đặt.
function pwItemInstall(force) {
  return { id: "install", priority: 3, force: !!force, autoCloseMs: force ? 0 : 20000,
    canShow: () => (force || (!pwInstSnoozed() && pwEngaged())) && pwInstallMode() !== null,
    build: pwBuildInstall,
    onShow: api => { if (!force) { const s = pwInstState(); s.shown = (s.shown | 0) + 1; pwInstSave(s); } pwTrack("install_prompt_shown", api.info || {}); },
    onClose: reason => {
      if (reason === "user") pwInstMarkDone("user");                              // người dùng báo đã thêm rồi: nhớ vĩnh viễn
      else if (reason === "guided") { const s = pwInstState(); s.guided = true; pwInstSave(s); }
      else if (reason === "dismiss" && !force) { const s = pwInstState(); s.snoozeAt = Date.now(); pwInstSave(s); }
    } };
}
function pwEnqueue(item) {
  try {
    if ((pwCur && pwCur.id === item.id) || pwQueue.some(q => q.id === item.id)) return;
    pwQueue.push(item); pwQueue.sort((a, b) => a.priority - b.priority);
    if (!pwTimer) pwTimer = setInterval(pwTick, 1200);
    pwTick();
  } catch (e) {}
}
function pwOpen(item) {
  const api = { info: null, close: reason => { if (pwCur && pwCur.api === api) pwClose(reason); } };
  const el = item.build(api);
  if (!el) return false;
  pwCur = { id: item.id, item, el, api, vis: 0, t: performance.now() };
  if (!item.force) pwSS.set("popup", "1");                                        // popup tự động: mỗi phiên chỉ một (hướng dẫn do người dùng tự mở thì không tính)
  pwRoot().replaceChildren(el);
  try { item.onShow && item.onShow(api); } catch (e) {}
  return true;
}
function pwClose(reason) {
  const c = pwCur; if (!c) return;
  pwCur = null;
  try { c.el.remove(); } catch (e) {}
  try { c.item.onClose && c.item.onClose(reason); } catch (e) {}
}
function pwTick() {
  try {
    const busyUi = camState !== "idle" || panelRoot.classList.contains("open") || isMenuOpen();      // đang quét/đang mở menu: không che
    if (pwCur) {
      const c = pwCur, typing = document.activeElement === barcodeInput, now = performance.now(), dt = now - c.t; c.t = now;
      c.el.hidden = busyUi || typing;                                             // đang quét hoặc đang gõ mã: ẩn thẻ để không che thao tác
      if (!c.el.hidden && !document.hidden) c.vis += Math.min(dt, 2000);          // chỉ tính thời gian thẻ THỰC SỰ đang hiện
      if (c.item.autoCloseMs && !c.api.keep && c.vis >= c.item.autoCloseMs) c.api.close("dismiss");   // bị phớt lờ: tự đóng (tính như "Để sau")
      return;
    }
    if (!pwQueue.length) { clearInterval(pwTimer); pwTimer = null; return; }
    if (busyUi || document.hidden || document.activeElement === barcodeInput) return;               // đang gõ mã: bàn phím đã che bớt màn hình
    while (pwQueue.length) {
      const i = pwQueue.findIndex(q => q.force || pwSS.get("popup") !== "1");
      if (i < 0) { pwQueue.length = 0; break; }                                   // phiên này đã hiện một popup: bỏ phần còn lại, lần mở sau mới xét lại
      const item = pwQueue.splice(i, 1)[0];
      let ok = false; try { ok = item.canShow(); } catch (e) {}
      if (ok && pwOpen(item)) return;
    }
    if (!pwQueue.length) { clearInterval(pwTimer); pwTimer = null; }
  } catch (e) {}
}
function pwOnKey(e) {
  try {
    if (e.key !== "Escape" || e.defaultPrevented || !pwCur || pwCur.el.hidden || pwCur.item.noEsc) return;
    if (panelRoot.classList.contains("open") || isMenuOpen()) return;
    pwCur.api.close(pwCur.id === "inapp" ? "continue" : "dismiss");
  } catch (er) {}
}

// ---------- Panel "Cài đặt & thông báo" ----------
const pwRefs = {};
function pwSyncControls() {
  try {
    const r = pwRefs;
    if (pwCur && pwCur.id === "consent" && pwGaConsent() !== null) pwCur.api.close("decided");
    if (!r.hint) return;                                                         // panel chưa được mở lần nào
    const pref = pwNotifPref(), supported = pwSystemNotifSupported(), perm = pwPerm();
    r.inPage.cb.checked = pref.inPage;
    r.sys.l.hidden = !supported;
    r.sys.cb.checked = supported && pref.system && perm === "granted";
    const lines = [];
    if (!supported) lines.push("Trình duyệt này không cho trang web đang mở gửi thông báo hệ thống, nên chỉ dùng thông báo trong trang.");
    else if (perm === "denied") lines.push("Quyền thông báo của trình duyệt đang bị từ chối nên ứng dụng dùng thông báo trong trang. Muốn bật lại, hãy cấp quyền trong cài đặt trang web của trình duyệt.");
    else if (r.sys.cb.checked) lines.push("Đang dùng thông báo của trình duyệt khi trang web đang mở.");
    lines.push("Khi đã đóng trang, ứng dụng không thể gửi thông báo nền (chưa có Push/Service Worker).");
    setStatus(r.hint, lines.join("\n"));
    if (r.ga) {
      const blocked = pwPrivacySignal();
      r.ga.cb.checked = pwGaAllowed(); r.ga.cb.disabled = blocked;
      setStatus(r.gaNote, blocked ? "Trình duyệt của bạn đang bật tín hiệu “Không theo dõi”, nên thống kê luôn tắt." : "");
    }
    if (r.instText) {
      const mode = pwInstallMode(), st = pwInstState(), running = pwIsStandalone();
      let text;
      if (running) text = "Bạn đang mở ứng dụng từ Màn hình chính. Ứng dụng sẽ không nhắc cài đặt nữa.";
      else if (st.how === "installed" || st.how === "native" || st.how === "app") text = "Ứng dụng đã được cài đặt. Sẽ không nhắc nữa.";
      else if (st.done) text = "Bạn đã báo là đã thêm vào Màn hình chính. Sẽ không nhắc nữa.";
      else if (mode === "native") text = "Trình duyệt cho phép cài đặt ứng dụng này.";
      else if (mode) text = "Xem cách thêm lối tắt của trang này vào Màn hình chính." + ((st.guided || (st.shown | 0) >= 2) ? " Ứng dụng sẽ không tự nhắc thêm." : "");
      else text = "Trình duyệt này chưa có cách thêm vào Màn hình chính mà trang web có thể hướng dẫn.";
      r.instText.textContent = text;
      r.instBtn.hidden = !mode || running;
      r.instDone.hidden = !mode || running || !!st.done;
    }
  } catch (e) {}
}
function pwRenderSettings(body) {
  const grid = pwEl("div", "adm-grid");
  const opt = label => { const l = pwEl("label", "pw-opt"), cb = document.createElement("input"); cb.type = "checkbox"; l.append(cb, pwEl("span", "", label)); return { l, cb }; };
  // 1) Thông báo giá mới
  const s1 = pwEl("section", "adm-sec");
  s1.append(pwEl("h3", "", "Thông báo khi có bảng giá mới"), pwEl("p", "", "Ứng dụng tự kiểm tra bảng giá mới khi bạn mở trang. Chỉ báo khi dữ liệu mới đã tải, kiểm tra và lưu xong."));
  const inPage = opt("Báo trong trang khi có bảng giá mới"), sys = opt("Dùng thông báo của trình duyệt (khi trang đang mở)");
  const hint = pwEl("div", "status"); hint.style.marginTop = "10px"; hint.setAttribute("aria-live", "polite");
  s1.append(inPage.l, sys.l, hint);
  inPage.cb.addEventListener("change", () => {
    pwLS.set("notifPage", inPage.cb.checked ? "on" : "off");
    if (inPage.cb.checked) pwTrack("notification_enabled", { mode: "in_page" });
    pwSyncControls();
  });
  sys.cb.addEventListener("change", async () => {
    if (sys.cb.checked) { sys.cb.disabled = true; try { await pwEnableSystemNotif(); } finally { sys.cb.disabled = false; pwSyncControls(); } }     // xin quyền chỉ ở đây, sau khi người dùng chủ động bật
    else { pwLS.set("notifSys", "off"); pwSyncControls(); }
  });
  Object.assign(pwRefs, { inPage, sys, hint });
  grid.append(s1);
  // 2) Thống kê ẩn danh (chỉ khi đã cấu hình GA4 thật)
  if (pwGaConfigured()) {
    const s2 = pwEl("section", "adm-sec");
    s2.append(pwEl("h3", "", "Thống kê ẩn danh"), pwEl("p", "", "Giúp cải thiện ứng dụng. Không gửi mã vạch, dữ liệu sản phẩm, file Excel hay nội dung bảng giá."));
    const ga = opt("Cho phép thống kê ẩn danh (Google Analytics)"), gaNote = pwEl("div", "status"); gaNote.style.marginTop = "10px";
    ga.cb.addEventListener("change", () => { pwLS.set("analytics", ga.cb.checked ? "granted" : "denied"); pwGaApply(); pwSyncControls(); });
    s2.append(ga.l, gaNote); Object.assign(pwRefs, { ga, gaNote }); grid.append(s2);
  }
  // 3) Thêm vào Màn hình chính
  const s3 = pwEl("section", "adm-sec"), instText = pwEl("p", "");
  const instBtn = pwBtn("Xem hướng dẫn", "light", () => { closePanel(); pwEnqueue(pwItemInstall(true)); });
  const instDone = pwBtn("Tôi đã thêm rồi, không nhắc nữa", "light", () => { pwInstMarkDone("user"); pwSyncControls(); });
  instDone.style.marginTop = "8px";
  s3.append(pwEl("h3", "", "Thêm vào Màn hình chính"), instText, instBtn, instDone); Object.assign(pwRefs, { instText, instBtn, instDone }); grid.append(s3);
  // 4) Đang mở trong trình duyệt nhúng
  if (pwEnv && pwEnv.isInApp) {
    const s4 = pwEl("section", "adm-sec");
    s4.append(pwEl("h3", "", "Trình duyệt hiện tại"), pwEl("p", "", "Trang đang mở trong trình duyệt của một ứng dụng khác, có thể hạn chế camera và việc lưu dữ liệu."),
      pwBtn("Hướng dẫn mở bằng trình duyệt ngoài", "light", () => { closePanel(); pwEnqueue(pwItemInApp(true)); }));
    grid.append(s4);
  }
  body.append(grid);
  pwSyncControls();
}

function pwInit() {
  if (pwInited) return; pwInited = true;
  try { pwEnv = pwDetectInApp(); } catch (e) { pwEnv = { isInApp: false, name: "", reliable: true }; }
  pwInstDetect();                                                                 // đang chạy từ Màn hình chính thì ghi nhớ ngay: không bao giờ hỏi cài đặt
  // beforeinstallprompt có thể phát sớm: phải đăng ký ngay lúc chạy script (một lần duy nhất nhờ pwInited).
  try { window.addEventListener("beforeinstallprompt", pwOnBeforeInstall); window.addEventListener("appinstalled", pwOnInstalled); } catch (e) {}
  try { const b = $("pwOpenSettings"); if (b) b.addEventListener("click", () => openPanel("settings", b)); } catch (e) {}
  try { document.addEventListener("keydown", pwOnKey); document.addEventListener("visibilitychange", pwOnVisible); } catch (e) {}
  try { barcodeInput.addEventListener("focus", pwTick); barcodeInput.addEventListener("blur", pwTick); } catch (e) {}   // gõ mã: ẩn thẻ ngay, gõ xong: hiện lại
  afterPaint(() => {                                                              // giao diện hiện trước; việc bổ sung chạy sau, không chặn ứng dụng
    try { pwGaApply(); } catch (e) {}
    try {
      if (pwEnv.isInApp && !pwLS.get("inapp")) setTimeout(() => pwEnqueue(pwItemInApp(false)), 800);
      if (pwGaConfigured() && PW_CFG.requireAnalyticsConsent && !pwPrivacySignal() && pwGaConsent() === null) setTimeout(() => pwEnqueue(pwItemConsent()), 2500);
      setTimeout(() => { if (pwEngaged() && !pwInstSnoozed()) pwEnqueue(pwItemInstall(false)); }, 6000);   // chỉ với người đã dùng thật; mỗi phiên tối đa một popup tự động
    } catch (e) {}
    try { pwScheduleAutoCheck(); } catch (e) {}
  });
}
// ===================== KHỞI ĐỘNG =====================
buildMenu(); showEnvNotice();
$("fileLabel").addEventListener("pointerdown", () => { loadLib("xlsx").catch(() => {}); }, { passive: true });          // người dùng sắp chọn file: nạp trước thư viện Excel
$("startCamera").addEventListener("pointerdown", () => { if (!$("startCamera").disabled) loadLib("zxing").catch(() => {}); }, { passive: true });   // sắp quét: nạp trước thư viện camera
// Khóa việc thêm file NGAY (đồng bộ) để không file nào chen vào trước khi dữ liệu cũ được khôi phục; phần việc nặng chạy sau khi vẽ xong.
if (ENV.features.indexedDB) { restoring = true; document.body.classList.add("restoring"); fileInput.disabled = true; }
$("adminLink").addEventListener("click", e => { e.preventDefault(); openPanel("admin", $("adminLink")); });
afterPaint(() => { restoreSavedFiles(); gsLoadRun = loadGs(); });                       // giao diện hiện trước, khôi phục dữ liệu chạy sau
try { pwInit(); } catch (error) { console.warn("Không khởi tạo được phần bổ sung:", error); }   // [bổ sung] GA4, thông báo giá, popup; lỗi ở đây không ảnh hưởng ứng dụng
})();