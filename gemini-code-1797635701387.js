const STORAGE_KEY = "camera_inventory_v2";

let allowedCodes = new Set();
let inventory = new Map(); // code -> { code, qty, inList }

let stream = null;
let worker = null;
let autoScanActive = false;
let isRecognizing = false;
let autoScanTimer = null;

let lastAutoCode = "";
let lastAutoTime = 0;
const COOLDOWN_MS = 2200; // منع إضافة نفس الكود تلقائياً أكثر من مرة خلال 2.2 ثانية

const video = document.getElementById("video");
const canvas = document.getElementById("canvas");
const statusEl = document.getElementById("status");
const tbody = document.getElementById("inventoryBody");

const startCamBtn = document.getElementById("startCamBtn");
const toggleAutoBtn = document.getElementById("toggleAutoBtn");
const scanNowBtn = document.getElementById("scanNowBtn");
const exportBtn = document.getElementById("exportBtn");
const resetQtyBtn = document.getElementById("resetQtyBtn");

// تحميل البيانات المحفوظة عند فتح الصفحة
loadFromStorage();
renderTable();

// تهيئة محرك Tesseract مرة واحدة لسرعة المسح المستمر
async function ensureWorker() {
  if (!worker) {
    statusEl.textContent = "الحالة: جاري تجهيز محرك قراءة النصوص...";
    worker = await Tesseract.createWorker("eng");
    await worker.setParameters({
      tessedit_char_whitelist: "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789-"
    });
  }
  return worker;
}

// 1. قراءة ملف Excel
document.getElementById("excelInput").addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;

  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });

  allowedCodes.clear();
  for (const row of rows) {
    if (!row || row[0] === undefined || row[0] === null) continue;
    const code = normalizeCode(String(row[0]));
    if (!code || code === "CODE" || code === "الكود") continue;

    allowedCodes.add(code);
    if (!inventory.has(code)) {
      inventory.set(code, { code, qty: 0, inList: true });
    } else {
      inventory.get(code).inList = true;
    }
  }

  saveToStorage();
  renderTable();
  statusEl.textContent = `الحالة: تم تحميل ${allowedCodes.size} كوداً من ملف Excel.`;
  e.target.value = "";
});

// 2. تشغيل الكاميرا الخلفية
startCamBtn.addEventListener("click", async () => {
  try {
    if (stream) {
      stopCamera();
      return;
    }

    stream = await navigator.mediaDevices.getUserMedia({
      video: {
        facingMode: { ideal: "environment" },
        width: { ideal: 1280 },
        height: { ideal: 720 }
      },
      audio: false
    });

    video.srcObject = stream;
    await video.play();

    startCamBtn.textContent = "إيقاف الكاميرا";
    toggleAutoBtn.disabled = false;
    scanNowBtn.disabled = false;

    await ensureWorker();
    statusEl.textContent = "الحالة: الكاميرا جاهزة. يمكنك تشغيل المسح المستمر أو الضغط على مسح الآن.";
  } catch (err) {
    statusEl.textContent = "الحالة: تعذر فتح الكاميرا (تأكد من HTTPS وصلاحية الكاميرا).";
  }
});

function stopCamera() {
  stopAutoScan();
  if (stream) {
    stream.getTracks().forEach((t) => t.stop());
    stream = null;
  }
  video.srcObject = null;
  startCamBtn.textContent = "تشغيل الكاميرا";
  toggleAutoBtn.disabled = true;
  scanNowBtn.disabled = true;
  statusEl.textContent = "الحالة: تم إيقاف الكاميرا.";
}

// 3. تشغيل / إيقاف المسح المستمر
toggleAutoBtn.addEventListener("click", async () => {
  if (autoScanActive) {
    stopAutoScan();
    statusEl.textContent = "الحالة: تم إيقاف المسح المستمر.";
  } else {
    await ensureWorker();
    autoScanActive = true;
    toggleAutoBtn.textContent = "إيقاف المسح المستمر";
    toggleAutoBtn.classList.remove("btn-warn");
    toggleAutoBtn.classList.add("btn-danger");
    statusEl.textContent = "الحالة: المسح المستمر نشط... ضع الكود داخل الإطار الأخضر.";
    scheduleNextFrame();
  }
});

function stopAutoScan() {
  autoScanActive = false;
  if (autoScanTimer) {
    clearTimeout(autoScanTimer);
    autoScanTimer = null;
  }
  toggleAutoBtn.textContent = "تشغيل المسح المستمر";
  toggleAutoBtn.classList.remove("btn-danger");
  toggleAutoBtn.classList.add("btn-warn");
}

function scheduleNextFrame() {
  if (!autoScanActive || !stream) return;
  autoScanTimer = setTimeout(async () => {
    await processFrame({ isAuto: true });
    scheduleNextFrame();
  }, 700);
}

// مسح فوري بزر واحد
scanNowBtn.addEventListener("click", async () => {
  if (!stream) return;
  await ensureWorker();
  await processFrame({ isAuto: false });
});

// التقاط منطقة الإطار الأخضر وقراءة النص
async function processFrame({ isAuto }) {
  if (isRecognizing || video.readyState < 2) return;
  isRecognizing = true;

  try {
    const vw = video.videoWidth;
    const vh = video.videoHeight;

    // يطابق تقريباً مقاس scan-box (76% عرض × 26% ارتفاع في المنتصف)
    const cropW = Math.floor(vw * 0.76);
    const cropH = Math.floor(vh * 0.26);
    const cropX = Math.floor((vw - cropW) / 2);
    const cropY = Math.floor((vh - cropH) / 2);

    canvas.width = cropW;
    canvas.height = cropH;
    const ctx = canvas.getContext("2d");
    ctx.drawImage(video, cropX, cropY, cropW, cropH, 0, 0, cropW, cropH);

    const activeWorker = await ensureWorker();
    const { data } = await activeWorker.recognize(canvas);
    const code = extractTargetCode(data.text);

    if (code) {
      handleDetectedCode(code, isAuto);
    } else if (!isAuto) {
      statusEl.textContent = `الحالة: لم يُعرف كود واضح. النص المقروء: "${data.text.trim()}"`;
    }
  } catch (e) {
    if (!isAuto) {
      statusEl.textContent = "الحالة: حدث خطأ أثناء قراءة الإطار.";
    }
  } finally {
    isRecognizing = false;
  }
}

// مطابقة النص مع ملف Excel أو استخراج نمط مثل BN96-52596A
function extractTargetCode(rawText) {
  const upper = rawText.toUpperCase();
  const compact = upper.replace(/[^A-Z0-9-]/g, "");

  for (const code of allowedCodes) {
    if (compact.includes(code)) {
      return code;
    }
  }

  const match = upper.match(/[A-Z0-9]{2,8}-[A-Z0-9]{2,10}/);
  if (match) {
    return normalizeCode(match[0]);
  }
  return null;
}

function normalizeCode(val) {
  return val.trim().toUpperCase().replace(/\s+/g, "");
}

// 4. إضافة +1 دون تكرار الصف
function handleDetectedCode(code, isAuto) {
  const now = Date.now();
  if (isAuto && code === lastAutoCode && now - lastAutoTime < COOLDOWN_MS) {
    return;
  }

  if (isAuto) {
    lastAutoCode = code;
    lastAutoTime = now;
  }

  setCodeQuantity(code, (inventory.get(code)?.qty || 0) + 1, true);
}

// تعديل الكمية (سواء بإضافة +1 من الكاميرا أو تعديل يدوي من الجدول)
function setCodeQuantity(code, newQty, notify = false) {
  const cleanQty = Math.max(0, Math.floor(Number(newQty) || 0));
  const inList = allowedCodes.size === 0 ? true : allowedCodes.has(code);

  const item = inventory.get(code) || { code, qty: 0, inList };
  item.qty = cleanQty;
  item.inList = inList;
  inventory.set(code, item);

  saveToStorage();
  renderTable();

  if (notify) {
    statusEl.textContent = `الحالة: تم تحديث الكود ${code} — الكمية الحالية: ${item.qty}`;
  }
}

// 5. رسم الجدول وتفعيل التعديل اليدوي لكل صف
function renderTable() {
  tbody.innerHTML = "";
  let index = 1;
  let totalQty = 0;

  for (const item of inventory.values()) {
    totalQty += item.qty;

    const tr = document.createElement("tr");
    const badgeClass = item.inList ? "badge-ok" : "badge-new";
    const statusLabel = item.inList ? "معتمد" : "خارج الملف";

    tr.innerHTML = `
      <td>${index++}</td>
      <td><strong>${item.code}</strong></td>
      <td><span class="${badgeClass}">${statusLabel}</span></td>
      <td>
        <div class="qty-box">
          <button type="button" class="qty-btn dec-btn" title="إنقاص 1">-</button>
          <input type="number" min="0" step="1" class="qty-input" value="${item.qty}" aria-label="كمية ${item.code}" />
          <button type="button" class="qty-btn inc-btn" title="زيادة 1">+</button>
        </div>
      </td>
    `;

    const decBtn = tr.querySelector(".dec-btn");
    const incBtn = tr.querySelector(".inc-btn");
    const qtyInput = tr.querySelector(".qty-input");

    decBtn.addEventListener("click", () => {
      setCodeQuantity(item.code, item.qty - 1, true);
    });

    incBtn.addEventListener("click", () => {
      setCodeQuantity(item.code, item.qty + 1, true);
    });

    qtyInput.addEventListener("change", (e) => {
      setCodeQuantity(item.code, e.target.value, true);
    });

    tbody.appendChild(tr);
  }

  document.getElementById("totalCodesEl").textContent = `إجمالي الأكواد: ${inventory.size}`;
  document.getElementById("totalQtyEl").textContent = `إجمالي القطع المجردودة: ${totalQty}`;
}

// تصفير جميع الكميات مع الإبقاء على الأكواد
resetQtyBtn.addEventListener("click", () => {
  for (const item of inventory.values()) {
    item.qty = 0;
  }
  lastAutoCode = "";
  saveToStorage();
  renderTable();
  statusEl.textContent = "الحالة: تم تصفير جميع الكميات.";
});

// 6. تصدير الجرد النهائي إلى Excel
exportBtn.addEventListener("click", () => {
  const rows = Array.from(inventory.values()).map((item) => ({
    "الكود": item.code,
    "الحالة": item.inList ? "معتمد" : "خارج الملف",
    "الكمية": item.qty
  }));

  const ws = XLSX.utils.json_to_sheet(rows);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "الجرد");
  XLSX.writeFile(wb, "تقرير_الجرد.xlsx");
});

// حفظ واسترجاع الحالة محلياً
function saveToStorage() {
  const payload = {
    allowed: Array.from(allowedCodes),
    items: Array.from(inventory.values())
  };
  localStorage.setItem(STORAGE_KEY, JSON.stringify(payload));
}

function loadFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (!raw) return;
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed.allowed)) {
      allowedCodes = new Set(parsed.allowed);
    }
    if (Array.isArray(parsed.items)) {
      inventory = new Map(parsed.items.map((it) => [it.code, it]));
    }
  } catch (_) {}
}