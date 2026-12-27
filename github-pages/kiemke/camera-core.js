// TRÍCH NGUYÊN VĂN từ trang tra cứu giá
"use strict";
const camera=document.getElementById("camera");
let reader=null,controls=null,sessionId=0,flashOn=false,flashBusy=false,torchSupported=false;
function barcodeString(value) {
  if (value === null || value === undefined) return "";
  let text = String(value).trim();
  // Sửa trường hợp Excel đọc mã số thành dạng số nguyên có đuôi .0.
  // Không bỏ số 0 ở đầu mã vạch.
  if (/^\d+\.0+$/.test(text)) text = text.replace(/\.0+$/, "");
  return text;
}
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
