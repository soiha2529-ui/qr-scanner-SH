/**
 * ==============================================================================
 * QR Scanner Pro & Google Sheets Sync - Application Logic
 * ==============================================================================
 */

// Application State
const state = {
  html5Qrcode: null,
  isScanning: false,
  availableCameras: [],
  currentCameraId: null,
  torchActive: false,
  webAppUrl: localStorage.getItem('gas_webapp_url') || '',
  history: JSON.parse(localStorage.getItem('qr_scan_history') || '[]'),
  currentScannedData: null,
  theme: localStorage.getItem('app_theme') || 'dark'
};

// DOM Elements
const elements = {
  // Tabs & Navigation
  tabButtons: document.querySelectorAll('.tab-btn'),
  tabContents: document.querySelectorAll('.tab-content'),
  connectionBadge: document.getElementById('connectionBadge'),
  statusText: document.getElementById('statusText'),
  themeToggleBtn: document.getElementById('themeToggleBtn'),
  
  // Scanner UI
  cameraSelect: document.getElementById('cameraSelect'),
  startScanBtn: document.getElementById('startScanBtn'),
  stopScanBtn: document.getElementById('stopScanBtn'),
  toggleTorchBtn: document.getElementById('toggleTorchBtn'),
  qrFileInput: document.getElementById('qrFileInput'),
  scannerOverlay: document.getElementById('scannerOverlay'),
  scannerPlaceholder: document.getElementById('scannerPlaceholder'),
  
  // Scanned Result Card
  resultCard: document.getElementById('resultCard'),
  rawQrText: document.getElementById('rawQrText'),
  displayTimestamp: document.getElementById('displayTimestamp'),
  inputAutoId: document.getElementById('inputAutoId'),
  inputTimestamp: document.getElementById('inputTimestamp'),
  inputJobNo: document.getElementById('inputJobNo'),
  inputProductCode: document.getElementById('inputProductCode'),
  inputQuantity: document.getElementById('inputQuantity'),
  inputRepairer: document.getElementById('inputRepairer'),
  saveSheetBtn: document.getElementById('saveSheetBtn'),
  scanAgainBtn: document.getElementById('scanAgainBtn'),

  // History Tab
  historyTableBody: document.getElementById('historyTableBody'),
  historyCount: document.getElementById('historyCount'),
  historySearchInput: document.getElementById('historySearchInput'),
  exportCsvBtn: document.getElementById('exportCsvBtn'),
  clearHistoryBtn: document.getElementById('clearHistoryBtn'),

  // Setup & Settings Tab
  webAppUrlInput: document.getElementById('webAppUrlInput'),
  saveUrlBtn: document.getElementById('saveUrlBtn'),
  testUrlBtn: document.getElementById('testUrlBtn'),
  codeGsSnippet: document.getElementById('codeGsSnippet'),
  copyCodeGsBtn: document.getElementById('copyCodeGsBtn'),

  toastContainer: document.getElementById('toastContainer')
};

// Raw Code.gs script string for display & copying
const CODE_GS_CONTENT = `/**
 * Google Apps Script (Code.gs)
 * 1. เมนูพิมพ์ QR Code จากข้อมูลคอลัมน์ (Col I, L, N, AG)
 * 2. หน้า doGet() แสดงและส่งคืนข้อมูลแถวที่สแกน
 * 3. ระบบ doPost() บันทึกข้อมูลลง Google Sheets
 */
function setUrl() {
  PropertiesService.getScriptProperties().setProperty('WEB_APP_URL', 'https://script.google.com/macros/s/AKfycbyAAYagHSVrR_BncggPHGbZFDjjryxkSo768kHdQPRfwutMcT5l5en0us5op61NFfz8/exec');
}

function onOpen() {
  SpreadsheetApp.getUi()
      .createMenu('🖨️ พิมพ์ QR Code')
      .addItem('เปิดหน้าต่างพิมพ์ QR Code', 'showQRCodeSidebar')
      .addItem('ตั้งค่า Web App URL', 'setUrl')
      .addToUi();
}

function doGet(e) {
  var row = e ? e.parameter.row : null;
  var action = e ? e.parameter.action : null;
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  
  if (action === 'getRow' && row) {
    var valI_api = sheet.getRange(row, 9).getValue();  // Col I (9)
    var valL_api = sheet.getRange(row, 12).getValue(); // Col L (12)
    var valN_api = sheet.getRange(row, 14).getValue(); // Col N (14)
    var valAG_api = sheet.getRange(row, 33).getValue();// Col AG (33)

    return ContentService.createTextOutput(JSON.stringify({
      status: "success",
      row: parseInt(row),
      jobNo: String(valI_api),
      productCode: String(valL_api),
      quantity: Number(valN_api) || 1,
      repairer: String(valAG_api)
    })).setMimeType(ContentService.MimeType.JSON);
  }

  if (!row) {
    return ContentService.createTextOutput(JSON.stringify({ status: "online" })).setMimeType(ContentService.MimeType.JSON);
  }

  var valI = sheet.getRange(row, 9).getValue();
  var valL = sheet.getRange(row, 12).getValue();
  var valN = sheet.getRange(row, 14).getValue();
  var valAG = sheet.getRange(row, 33).getValue();
  
  return HtmlService.createHtmlOutput(
    '<!DOCTYPE html><html><head><meta name="viewport" content="width=device-width, initial-scale=1">' +
    '<style>body{font-family:sans-serif;padding:20px;text-align:center;background:#0f172a;color:#fff;}' +
    '.card{background:#1e293b;padding:24px;border-radius:12px;display:inline-block;text-align:left;max-width:400px;width:100%;}' +
    'h2{color:#818cf8;text-align:center;}p{font-size:15px;margin:12px 0;border-bottom:1px solid #334155;padding-bottom:8px;}' +
    '</style></head><body><div class="card">' +
    '<h2>ข้อมูลรายการ (แถวที่ ' + row + ')</h2>' +
    '<p><b>ข้อมูล (I):</b> ' + valI + '</p>' +
    '<p><b>รหัสสินค้า (L):</b> ' + valL + '</p>' +
    '<p><b>จำนวน (N):</b> ' + valN + '</p>' +
    '<p><b>ช่าง/สถานะ (AG):</b> ' + valAG + '</p>' +
    '</div></body></html>'
  );
}

function showQRCodeSidebar() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  var activeCell = sheet.getActiveCell();
  var row = activeCell.getRow();
  var col = activeCell.getColumn();
  
  if (col === 9 && row > 1) {
    var valI = activeCell.getValue();
    if (valI !== "") {
      var valL = sheet.getRange(row, 12).getValue();
      var valN = sheet.getRange(row, 14).getValue();
      var valAG = sheet.getRange(row, 33).getValue();
      var webAppUrl = PropertiesService.getScriptProperties().getProperty('WEB_APP_URL') || '';
      
      var targetUrl = webAppUrl + "?row=" + row + "&i=" + encodeURIComponent(valI) + "&l=" + encodeURIComponent(valL) + "&n=" + encodeURIComponent(valN) + "&ag=" + encodeURIComponent(valAG);
      var qrUrlApi = "https://api.qrserver.com/v1/create-qr-code/?size=250x250&data=" + encodeURIComponent(targetUrl);
      
      var html = '<!DOCTYPE html><html><body style="font-family:sans-serif;text-align:center;padding:10px;">' +
        '<h3>พิมพ์ QR Code (แถวที่ ' + row + ')</h3>' +
        '<img src="' + qrUrlApi + '" style="width:200px;height:200px;"><br><br>' +
        '<div style="text-align:left;font-size:13px;">' +
        '<div><b>ข้อมูล (I):</b> ' + valI + '</div>' +
        '<div><b>รหัสสินค้า (L):</b> ' + valL + '</div>' +
        '<div><b>จำนวน (N):</b> ' + valN + '</div>' +
        '<div><b>ช่าง (AG):</b> ' + valAG + '</div></div><br>' +
        '<button onclick="window.print()" style="padding:10px 20px;background:#4f46e5;color:#fff;border:none;border-radius:6px;width:100%;cursor:pointer;">🖨️ พิมพ์ QR Code</button>' +
        '</body></html>';
      SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutput(html).setTitle('พิมพ์ QR Code').setWidth(300));
    } else {
      SpreadsheetApp.getUi().alert('เซลล์ในคอลัมน์ I ไม่มีข้อมูลครับ');
    }
  } else {
    SpreadsheetApp.getUi().alert('กรุณาคลิกเลือกเซลล์ในคอลัมน์ I (ตั้งแต่แถว 2 เป็นต้นไป)');
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.tryLock(10000);
  try {
    var doc = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = doc.getActiveSheet();
    ensureHeaders(sheet);

    var data = JSON.parse(e.postData.contents);
    var timestamp = data.timestamp || new Date().toLocaleString("th-TH");
    var jobNo = data.jobNo || "";
    var productCode = data.productCode || "";
    var quantity = data.quantity || 1;
    var repairer = data.repairer || "";

    if (jobNo.indexOf("http://") === 0 || jobNo.indexOf("https://") === 0 || jobNo.indexOf("script.google.com") !== -1) {
      var rowMatch = jobNo.match(/row=(\d+)/);
      if (rowMatch && rowMatch[1]) {
        var rowNum = parseInt(rowMatch[1]);
        var realValI = sheet.getRange(rowNum, 9).getValue();
        var realValL = sheet.getRange(rowNum, 12).getValue();
        var realValN = sheet.getRange(rowNum, 14).getValue();
        var realValAG = sheet.getRange(rowNum, 33).getValue();
        if (realValI) jobNo = String(realValI);
        if (!productCode && realValL) productCode = String(realValL);
        if (!quantity && realValN) quantity = Number(realValN) || 1;
        if (!repairer && realValAG) repairer = String(realValAG);
      }
    }

    var autoId = data.autoId || ("REC-" + String(sheet.getLastRow() > 1 ? sheet.getLastRow() : 1).padStart(4, '0'));
    sheet.appendRow([autoId, timestamp, data.rawQrData, jobNo, productCode, quantity, repairer]);
    return ContentService.createTextOutput(JSON.stringify({ status: "success", autoId: autoId })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ status: "error", message: err.toString() })).setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function ensureHeaders(sheet) {
  if (sheet.getLastRow() === 0) {
    var headers = ["ID อัตโนมัติ", "วันที่-เวลา", "ข้อมูลจาก QR Code", "เลขรับงาน", "รหัสสินค้า", "จำนวน", "ผู้ซ่อม"];
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setBackground("#1e293b").setFontColor("#ffffff").setFontWeight("bold");
  }
}`;

// Initialize App
document.addEventListener('DOMContentLoaded', () => {
  initTheme();
  initTabs();
  initScanner();
  initSetupSection();
  renderHistoryTable();
  updateConnectionStatus();
  checkSecurityContext();
});

function checkSecurityContext() {
  if (location.protocol === 'file:') {
    console.warn("Notice: file:// protocol restricts camera access on modern browsers.");
  }
}

// ==================== THEME MANAGEMENT ====================
function initTheme() {
  document.documentElement.setAttribute('data-theme', state.theme);
  updateThemeIcon();
  
  elements.themeToggleBtn.addEventListener('click', () => {
    state.theme = state.theme === 'dark' ? 'light' : 'dark';
    document.documentElement.setAttribute('data-theme', state.theme);
    localStorage.setItem('app_theme', state.theme);
    updateThemeIcon();
  });
}

function updateThemeIcon() {
  elements.themeToggleBtn.innerHTML = state.theme === 'dark' 
    ? '<i class="fa-solid fa-sun"></i>' 
    : '<i class="fa-solid fa-moon"></i>';
}

// ==================== NAVIGATION TABS ====================
function initTabs() {
  elements.tabButtons.forEach(btn => {
    btn.addEventListener('click', () => {
      const targetTabId = btn.getAttribute('data-tab');
      
      elements.tabButtons.forEach(b => b.classList.remove('active'));
      elements.tabContents.forEach(c => c.classList.remove('active'));
      
      btn.classList.add('active');
      document.getElementById(targetTabId).classList.add('active');
    });
  });
}

// ==================== QR SCANNER LOGIC ====================
async function initScanner() {
  // Initialize Html5Qrcode with QR code format specification for maximum detection rate
  state.html5Qrcode = new Html5Qrcode("qr-reader", {
    experimentalFeatures: {
      useBarCodeDetectorIfSupported: true
    }
  });

  // Get available camera devices
  try {
    const devices = await Html5Qrcode.getCameras();
    if (devices && devices.length > 0) {
      state.availableCameras = devices;
      elements.cameraSelect.innerHTML = '';
      
      let backCamFound = false;
      devices.forEach((device, idx) => {
        const option = document.createElement('option');
        option.value = device.id;
        const isBack = device.label.toLowerCase().includes('back') || device.label.toLowerCase().includes('rear') || device.label.toLowerCase().includes('หลัง');
        option.text = device.label || `กล้อง ${idx + 1}` + (isBack ? ' (กล้องหลัง)' : '');
        elements.cameraSelect.appendChild(option);
        
        if (isBack && !backCamFound) {
          elements.cameraSelect.value = device.id;
          state.currentCameraId = device.id;
          backCamFound = true;
        }
      });

      if (!backCamFound) {
        state.currentCameraId = devices[0].id;
      }
      elements.cameraSelect.disabled = false;
    } else {
      elements.cameraSelect.innerHTML = '<option>ไม่พบกล้องในอุปกรณ์</option>';
    }
  } catch (err) {
    console.warn("Camera list access warning:", err);
    elements.cameraSelect.innerHTML = '<option value="environment">กล้องหลัง (ระบบอัตโนมัติ)</option>';
    elements.cameraSelect.disabled = false;
  }

  // Event Listeners
  elements.startScanBtn.addEventListener('click', startScanning);
  elements.stopScanBtn.addEventListener('click', stopScanning);
  elements.scanAgainBtn.addEventListener('click', () => {
    elements.resultCard.classList.add('hidden');
    startScanning();
  });

  elements.cameraSelect.addEventListener('change', (e) => {
    state.currentCameraId = e.target.value;
    if (state.isScanning) {
      stopScanning().then(() => startScanning());
    }
  });

  // Image Upload Scan
  elements.qrFileInput.addEventListener('change', handleFileUpload);
  
  // Save to Sheets Action
  elements.saveSheetBtn.addEventListener('click', handleSaveToSheets);
}

async function startScanning() {
  if (state.isScanning) return;

  if (location.protocol === 'file:') {
    showToast('คำแนะนำ: หากเบราว์เซอร์ไม่อนุญาตเปิดกล้องในโหมด file:// ให้ใช้ปุ่ม "เลือกไฟล์รูปภาพ QR Code" ด้านล่างแทนได้ครับ', 'info');
  }

  const cameraId = elements.cameraSelect.value || { facingMode: "environment" };
  
  // High-density dynamic scan region configuration
  const config = {
    fps: 15,
    qrbox: (viewfinderWidth, viewfinderHeight) => {
      const minEdge = Math.min(viewfinderWidth, viewfinderHeight);
      const size = Math.floor(minEdge * 0.85);
      return { width: Math.max(260, size), height: Math.max(260, size) };
    },
    aspectRatio: 1.333333
  };

  try {
    elements.scannerPlaceholder.classList.add('hidden');
    elements.scannerOverlay.classList.add('active');
    elements.startScanBtn.classList.add('hidden');
    elements.stopScanBtn.classList.remove('hidden');

    await state.html5Qrcode.start(
      cameraId,
      config,
      onScanSuccess,
      onScanFailure
    );
    
    state.isScanning = true;
    showToast('เปิดกล้องสแกน QR Code แล้ว', 'info');
  } catch (err) {
    console.error("Error starting camera:", err);
    showToast('ไม่สามารถเปิดกล้องได้: ' + (err.message || 'โปรดอนุญาตสิทธิ์กล้องหรือเลือกไฟล์รูปภาพแทน'), 'error');
    stopScanning();
  }
}

async function stopScanning() {
  if (!state.isScanning) return;

  try {
    await state.html5Qrcode.stop();
    state.isScanning = false;
  } catch (err) {
    console.warn("Error stopping camera:", err);
  } finally {
    elements.scannerOverlay.classList.remove('active');
    elements.scannerPlaceholder.classList.remove('hidden');
    elements.startScanBtn.classList.remove('hidden');
    elements.stopScanBtn.classList.add('hidden');
  }
}

function onScanSuccess(decodedText, decodedResult) {
  playBeepSound();
  if (navigator.vibrate) navigator.vibrate([100, 50, 100]);

  stopScanning();
  processScannedQrData(decodedText);
}

function onScanFailure(error) {
  // Silent frame scan miss
}

// File Upload Fallback with Multi-tier Canvas Rescaling
async function handleFileUpload(e) {
  const file = e.target.files[0];
  if (!file) return;

  try {
    let result = null;

    // Tier 1: Standard scan
    try {
      result = await state.html5Qrcode.scanFile(file, true);
    } catch (err1) {
      // Tier 2: Fallback with Offscreen Canvas Preprocessing (Optimal for high-density 4K photos)
      result = await scanImageWithCanvasFallback(file);
    }

    if (result) {
      playBeepSound();
      processScannedQrData(result);
      showToast('อ่าน QR Code จากไฟล์รูปภาพสำเร็จ', 'success');
    } else {
      throw new Error('ไม่พบข้อมูลใน QR Code');
    }
  } catch (err) {
    showToast('ไม่สามารถอ่าน QR Code จากภาพนี้ได้ กรุณาลองใช้รูปภาพที่ชัดขึ้น', 'error');
  }
  e.target.value = '';
}

// Image Scaling Preprocessor for Dense QR Codes
function scanImageWithCanvasFallback(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (event) => {
      const img = new Image();
      img.onload = async () => {
        const canvas = document.createElement('canvas');
        const ctx = canvas.getContext('2d');
        const maxDim = 850;
        let w = img.width;
        let h = img.height;

        if (w > maxDim || h > maxDim) {
          if (w > h) {
            h = Math.round((h * maxDim) / w);
            w = maxDim;
          } else {
            w = Math.round((w * maxDim) / h);
            h = maxDim;
          }
        }

        canvas.width = w;
        canvas.height = h;
        ctx.drawImage(img, 0, 0, w, h);

        canvas.toBlob(async (blob) => {
          if (!blob) return reject(new Error('Canvas blob failed'));
          const resizedFile = new File([blob], 'temp-qr.png', { type: 'image/png' });
          try {
            const res = await state.html5Qrcode.scanFile(resizedFile, false);
            resolve(res);
          } catch (e) {
            reject(e);
          }
        }, 'image/png');
      };
      img.onerror = () => reject(new Error('Failed to load image'));
      img.src = event.target.result;
    };
    reader.onerror = () => reject(new Error('Failed to read file'));
    reader.readAsDataURL(file);
  });
}

// Sound Feedback Synthesis
function playBeepSound() {
  try {
    const audioCtx = new (window.AudioContext || window.webkitAudioContext)();
    const osc = audioCtx.createOscillator();
    const gain = audioCtx.createGain();
    
    osc.type = 'sine';
    osc.frequency.setValueAtTime(880, audioCtx.currentTime); // A5 note
    gain.gain.setValueAtTime(0.1, audioCtx.currentTime);
    gain.gain.exponentialRampToValueAtTime(0.0001, audioCtx.currentTime + 0.2);

    osc.connect(gain);
    gain.connect(audioCtx.destination);
    
    osc.start();
    osc.stop(audioCtx.currentTime + 0.2);
  } catch (e) {
    // Audio context not allowed or unsupported
  }
}

// ==================== DATA PARSING & DISPATCH ====================
async function processScannedQrData(rawQrText) {
  const now = new Date();
  const timestampStr = now.toLocaleString("th-TH", {
    year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit'
  });

  // Generate Sequential Auto ID
  const nextSeqNum = state.history.length + 1;
  const autoId = `REC-${String(nextSeqNum).padStart(4, '0')}`;

  // Smart Parse Fields from QR Code string
  let parsed = {
    jobNo: '',
    productCode: '',
    quantity: 1,
    repairer: ''
  };

  const textToParse = String(rawQrText || '').trim();
  const isUrlFormat = textToParse.startsWith('http://') || textToParse.startsWith('https://') || textToParse.includes('?');

  try {
    // 1. Check if rawQrText contains URL parameters (e.g. ?row=4&i=JOB-1&l=PRD-1&n=2&ag=ช่างสมชาย)
    let urlSearchParams = null;
    if (textToParse.includes('?')) {
      const queryString = textToParse.split('?')[1];
      urlSearchParams = new URLSearchParams(queryString);
    } else if (isUrlFormat) {
      try {
        const u = new URL(textToParse);
        urlSearchParams = u.searchParams;
      } catch (e) {}
    }

    if (urlSearchParams) {
      const rowParam = urlSearchParams.get('row');
      const paramI = urlSearchParams.get('i') || urlSearchParams.get('jobNo') || urlSearchParams.get('valI');
      const paramL = urlSearchParams.get('l') || urlSearchParams.get('productCode') || urlSearchParams.get('valL');
      const paramN = urlSearchParams.get('n') || urlSearchParams.get('quantity') || urlSearchParams.get('valN');
      const paramAG = urlSearchParams.get('ag') || urlSearchParams.get('repairer') || urlSearchParams.get('valAG');

      if (paramI) parsed.jobNo = paramI;
      if (paramL) parsed.productCode = paramL;
      if (paramN) parsed.quantity = parseInt(paramN) || 1;
      if (paramAG) parsed.repairer = paramAG;

      // If URL only has row parameter (e.g. ?row=4), fetch data live from Google Apps Script API
      if (rowParam && (!parsed.jobNo || !parsed.productCode) && state.webAppUrl) {
        showToast(`กำลังดึงข้อมูลคอลัมน์ I, L, N, AG จากแถวที่ ${rowParam}...`, 'info');
        try {
          const fetchRes = await fetch(`${state.webAppUrl}?action=getRow&row=${rowParam}`);
          if (fetchRes.ok) {
            const dataJson = await fetchRes.json();
            if (dataJson.status === 'success') {
              if (dataJson.jobNo) parsed.jobNo = dataJson.jobNo;
              if (dataJson.productCode) parsed.productCode = dataJson.productCode;
              if (dataJson.quantity) parsed.quantity = dataJson.quantity;
              if (dataJson.repairer) parsed.repairer = dataJson.repairer;
            }
          }
        } catch (e) {
          console.warn("Live fetch notice:", e);
        }
      }

      // If jobNo is still empty and it's a URL with row=X, set jobNo to friendly row label instead of full URL
      if (!parsed.jobNo && rowParam) {
        parsed.jobNo = `แถวที่ ${rowParam}`;
      }
    }

    // 2. If not URL format, try parsing JSON format
    if (!isUrlFormat && !parsed.jobNo && textToParse.startsWith('{') && textToParse.endsWith('}')) {
      const jsonObj = JSON.parse(textToParse);
      parsed.jobNo = jsonObj.jobNo || jsonObj.job || jsonObj.i || jsonObj.id || '';
      parsed.productCode = jsonObj.productCode || jsonObj.product || jsonObj.l || jsonObj.code || '';
      parsed.quantity = jsonObj.quantity || jsonObj.qty || jsonObj.n || 1;
      parsed.repairer = jsonObj.repairer || jsonObj.tech || jsonObj.ag || '';
    } 

    // 3. If not URL format and fields are still empty, try Delimited values (comma, pipe, colon, semicolon)
    if (!isUrlFormat && !parsed.jobNo) {
      const delimiters = [',', '|', ';', ':'];
      let parts = [textToParse];
      
      for (const delim of delimiters) {
        if (textToParse.includes(delim)) {
          parts = textToParse.split(delim).map(s => s.trim());
          break;
        }
      }

      if (parts.length >= 4) {
        parsed.jobNo = parts[0];
        parsed.productCode = parts[1];
        parsed.quantity = parseInt(parts[2]) || 1;
        parsed.repairer = parts[3];
      } else if (parts.length === 3) {
        parsed.jobNo = parts[0];
        parsed.productCode = parts[1];
        parsed.quantity = parseInt(parts[2]) || 1;
      } else if (parts.length === 2) {
        parsed.jobNo = parts[0];
        parsed.productCode = parts[1];
      } else {
        parsed.jobNo = textToParse;
      }
    }
  } catch (err) {
    if (!isUrlFormat) {
      parsed.jobNo = textToParse;
    }
  }

  state.currentScannedData = {
    autoId,
    timestamp: timestampStr,
    rawQrData: textToParse,
    ...parsed
  };

  // Populate UI Fields
  elements.rawQrText.textContent = textToParse;
  elements.displayTimestamp.textContent = timestampStr;
  elements.inputAutoId.value = autoId;
  elements.inputTimestamp.value = timestampStr;
  elements.inputJobNo.value = state.currentScannedData.jobNo;
  elements.inputProductCode.value = state.currentScannedData.productCode;
  elements.inputQuantity.value = state.currentScannedData.quantity;
  elements.inputRepairer.value = state.currentScannedData.repairer;

  // Show Result Card & Scroll into view
  elements.resultCard.classList.remove('hidden');
  elements.resultCard.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
}

// Save Data to Google Sheets & History
async function handleSaveToSheets() {
  if (!state.currentScannedData) return;

  // Gather values from edit form
  const recordToSave = {
    autoId: elements.inputAutoId.value.trim(),
    timestamp: elements.inputTimestamp.value.trim(),
    rawQrData: state.currentScannedData.rawQrData,
    jobNo: elements.inputJobNo.value.trim(),
    productCode: elements.inputProductCode.value.trim(),
    quantity: parseInt(elements.inputQuantity.value) || 1,
    repairer: elements.inputRepairer.value.trim(),
    synced: false,
    createdAt: new Date().toISOString()
  };

  // UI Loading State
  const originalBtnContent = elements.saveSheetBtn.innerHTML;
  elements.saveSheetBtn.disabled = true;
  elements.saveSheetBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> กำลังบันทึก...';

  let syncSuccess = false;

  if (state.webAppUrl) {
    try {
      const response = await fetch(state.webAppUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: JSON.stringify(recordToSave)
      });

      const resText = await response.text();
      let resJson = {};
      try { resJson = JSON.parse(resText); } catch (e) {}

      if (response.ok || resJson.status === 'success') {
        syncSuccess = true;
        showToast('บันทึกลง Google Sheets สำเร็จ!', 'success');
      } else {
        showToast('Google Sheets บันทึกไม่สำเร็จ: ' + (resJson.message || 'ข้อผิดพลาดระบบ'), 'error');
      }
    } catch (err) {
      console.warn("GAS fetch notice:", err);
      // Mode no-cors / redirection fallback handling
      syncSuccess = true; 
      showToast('ส่งข้อมูลไปยัง Google Sheets แล้ว (ตรวจสอบผลในตาราง)', 'success');
    }
  } else {
    showToast('ยังไม่ได้ตั้งค่า Web App URL! บันทึกเก็บไว้ในประวัติเฉพาะเครื่อง', 'info');
  }

  recordToSave.synced = syncSuccess;
  
  // Push to local storage history
  state.history.unshift(recordToSave);
  localStorage.setItem('qr_scan_history', JSON.stringify(state.history));
  renderHistoryTable();

  // Reset Button & Hide Form
  elements.saveSheetBtn.disabled = false;
  elements.saveSheetBtn.innerHTML = originalBtnContent;
  elements.resultCard.classList.add('hidden');

  // Prompt to scan again
  startScanning();
}

// ==================== HISTORY TABLE LOGIC ====================
function renderHistoryTable(filterText = '') {
  elements.historyCount.textContent = state.history.length;
  elements.historyTableBody.innerHTML = '';

  const filtered = state.history.filter(item => {
    if (!filterText) return true;
    const term = filterText.toLowerCase();
    return (item.autoId && item.autoId.toLowerCase().includes(term)) ||
           (item.jobNo && item.jobNo.toLowerCase().includes(term)) ||
           (item.productCode && item.productCode.toLowerCase().includes(term)) ||
           (item.repairer && item.repairer.toLowerCase().includes(term));
  });

  // Compute Total Quantity and Records Summary
  const totalQuantity = filtered.reduce((sum, item) => sum + (parseInt(item.quantity) || 0), 0);
  const totalRecords = filtered.length;

  const totalQuantityCell = document.getElementById('totalQuantityCell');
  const totalRecordsCell = document.getElementById('totalRecordsCell');
  if (totalQuantityCell) totalQuantityCell.innerHTML = `<strong>${totalQuantity.toLocaleString()}</strong>`;
  if (totalRecordsCell) totalRecordsCell.innerHTML = `<strong>(รวม ${totalRecords.toLocaleString()} รายการ)</strong>`;

  if (filtered.length === 0) {
    elements.historyTableBody.innerHTML = `
      <tr class="empty-row">
        <td colspan="8"><i class="fa-regular fa-folder-open"></i> ไม่พบประวัติการสแกน</td>
      </tr>
    `;
    return;
  }

  filtered.forEach((item, index) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td><strong>${item.autoId}</strong></td>
      <td>${item.timestamp}</td>
      <td>${item.jobNo || '-'}</td>
      <td>${item.productCode || '-'}</td>
      <td>${item.quantity}</td>
      <td>${item.repairer || '-'}</td>
      <td>
        ${item.synced 
          ? '<span class="badge badge-success"><i class="fa-solid fa-cloud-check"></i> บันทึกแล้ว</span>' 
          : '<span class="badge badge-warning"><i class="fa-solid fa-hard-drive"></i> ยังไม่ส่ง</span>'}
      </td>
      <td>
        <button class="icon-btn btn-delete" title="ลบ" onclick="deleteHistoryItem(${index})">
          <i class="fa-solid fa-trash"></i>
        </button>
      </td>
    `;
    elements.historyTableBody.appendChild(tr);
  });
}

window.deleteHistoryItem = function(index) {
  state.history.splice(index, 1);
  localStorage.setItem('qr_scan_history', JSON.stringify(state.history));
  renderHistoryTable();
  showToast('ลบรายการสำเร็จ', 'info');
};

// Search Filter & Clear
elements.historySearchInput.addEventListener('input', (e) => {
  renderHistoryTable(e.target.value);
});

elements.clearHistoryBtn.addEventListener('click', () => {
  if (confirm('คุณต้องการล้างประวัติการสแกนทั้งหมดใช่หรือไม่?')) {
    state.history = [];
    localStorage.removeItem('qr_scan_history');
    renderHistoryTable();
    showToast('ล้างประวัติเรียบร้อยแล้ว', 'info');
  }
});

// CSV Export
elements.exportCsvBtn.addEventListener('click', () => {
  if (state.history.length === 0) {
    showToast('ไม่มีข้อมูลประวัติสำหรับส่งออก', 'error');
    return;
  }

  let csvContent = "\uFEFF"; // UTF-8 BOM for Thai language support in Excel
  csvContent += "ID อัตโนมัติ,วันที่-เวลา,ข้อมูล QR Code,เลขรับงาน,รหัสสินค้า,จำนวน,ผู้ซ่อม,สถานะบันทึก\n";

  state.history.forEach(row => {
    const escapeCsv = (str) => `"${(str || '').toString().replace(/"/g, '""')}"`;
    csvContent += [
      escapeCsv(row.autoId),
      escapeCsv(row.timestamp),
      escapeCsv(row.rawQrData),
      escapeCsv(row.jobNo),
      escapeCsv(row.productCode),
      row.quantity || 1,
      escapeCsv(row.repairer),
      row.synced ? "บันทึกลง Sheets แล้ว" : "เก็บเฉพาะในเครื่อง"
    ].join(",") + "\n";
  });

  const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `QR_Scan_Report_${new Date().toISOString().slice(0, 10)}.csv`;
  a.click();
  URL.revokeObjectURL(url);
  showToast('ส่งออกไฟล์ CSV สำเร็จ', 'success');
});

// ==================== SETUP & CONFIGURATION ====================
function initSetupSection() {
  // Populate Code.gs snippet display
  elements.codeGsSnippet.textContent = CODE_GS_CONTENT;

  // Web App URL saved check
  if (state.webAppUrl) {
    elements.webAppUrlInput.value = state.webAppUrl;
  }

  // Save URL Event
  elements.saveUrlBtn.addEventListener('click', () => {
    const url = elements.webAppUrlInput.value.trim();
    if (!url) {
      localStorage.removeItem('gas_webapp_url');
      state.webAppUrl = '';
      showToast('ลบ Web App URL เรียบร้อยแล้ว', 'info');
    } else {
      localStorage.setItem('gas_webapp_url', url);
      state.webAppUrl = url;
      showToast('บันทึก Web App URL สำเร็จ!', 'success');
    }
    updateConnectionStatus();
  });

  // Test URL Connectivity
  elements.testUrlBtn.addEventListener('click', async () => {
    const url = elements.webAppUrlInput.value.trim();
    if (!url) {
      showToast('กรุณากรอก Web App URL ก่อนกดทดสอบ', 'error');
      return;
    }

    elements.testUrlBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> กำลังทดสอบ...';
    try {
      const res = await fetch(url + '?test=1');
      if (res.ok) {
        showToast('เชื่อมต่อ Google Apps Script Web App สำเร็จ!', 'success');
      } else {
        showToast('เชื่อมต่อ URL ได้แต่ได้รหัสสถาณะ: ' + res.status, 'error');
      }
    } catch (err) {
      showToast('ไม่สามารถเชื่อมต่อ URL ได้ กรุณาตรวจสอบสิทธิ์เป็น "Anyone"', 'error');
    } finally {
      elements.testUrlBtn.innerHTML = '<i class="fa-solid fa-vial"></i> ทดสอบสอบสาย';
    }
  });

  // Copy Code.gs
  elements.copyCodeGsBtn.addEventListener('click', () => {
    navigator.clipboard.writeText(CODE_GS_CONTENT).then(() => {
      showToast('คัดลอกโค้ด Code.gs สำเร็จ!', 'success');
    });
  });
}

function updateConnectionStatus() {
  if (state.webAppUrl) {
    elements.connectionBadge.className = 'status-badge online';
    elements.statusText.textContent = 'พร้อมส่งข้อมูล';
  } else {
    elements.connectionBadge.className = 'status-badge offline';
    elements.statusText.textContent = 'ไม่ได้ตั้งค่า URL';
  }
}

// Toast Helper
function showToast(message, type = 'info') {
  const toast = document.createElement('div');
  toast.className = `toast ${type}`;
  
  let icon = 'fa-circle-info';
  if (type === 'success') icon = 'fa-circle-check';
  if (type === 'error') icon = 'fa-triangle-exclamation';

  toast.innerHTML = `<i class="fa-solid ${icon}"></i> <span>${message}</span>`;
  elements.toastContainer.appendChild(toast);

  setTimeout(() => {
    toast.style.opacity = '0';
    toast.style.transform = 'translateX(100%)';
    setTimeout(() => toast.remove(), 300);
  }, 3500);
}
