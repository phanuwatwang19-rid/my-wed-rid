/**
 * WiFi Speed Test — Google Apps Script backend
 *
 * เขียนผลลงใน Sheet เดิมที่มีอยู่แล้ว (gid=1077105695)
 * ตรงตาม column headers เดิม:
 *   เดือน | วันที่ | สถานที่ / จุดตรวจสอบ | ชื่อไวไฟ | WIFI 2.4 G / 5 G |
 *   ความเร็ว Download (Mbps) | ความเร็ว Upload (Mbps) | Ping (ms) |
 *   Signal Strength (dBm) | สถานะ | ปัญหาที่พบ | การแก้ไข | ผู้รับผิดชอบ | หมายเหตุ
 *
 * Setup:
 *   1) เพิ่มไฟล์นี้ใน Apps Script project เดียวกับ Code.gs
 *   2) ถ้ายังไม่มี doPost ใน Code.gs ก็ใช้ doPost ด้านล่างได้เลย
 *      ถ้ามีอยู่แล้วให้เพิ่ม case 'saveSpeedTest' ใน doPost เดิม
 *   3) Deploy ใหม่ (New deployment → Web app → Anyone can access)
 */

// ===================== SPEED TEST CONFIG =====================

// Speed Test มี spreadsheet แยกจาก IT Asset Dashboard (Code.gs)
// ID นี้ต้องตรงกับ SPREADSHEET_ID ใน speedtest.html
const SPEEDTEST_SPREADSHEET_ID = '1-G8C3X9N55uO3Hd4PvaZkjPD4ZeP6ww4kvxTbm19o-Y';

// GID ของ Sheet ที่เก็บข้อมูล Speed Test (ปี 2026) — ภายใน spreadsheet ข้างต้น
const SPEEDTEST_GID = 1077105695;

// Column headers ตรงกับ Sheet เดิม
const SPEEDTEST_HEADERS = [
  'เดือน',
  'วันที่',
  'สถานที่ / จุดตรวจสอบ',
  'ชื่อไวไฟ',
  'WIFI 2.4 G / 5 G',
  'ความเร็ว Download (Mbps)',
  'ความเร็ว Upload (Mbps)',
  'Ping (ms)',
  'Signal Strength (dBm)',
  'สถานะ',
  'ปัญหาที่พบ',
  'การแก้ไข',
  'ผู้รับผิดชอบ',
  'หมายเหตุ'
];

const THAI_MONTHS = [
  'มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน',
  'กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'
];

// ===================== WEB APP HANDLER =====================

/**
 * เสิร์ฟหน้า Speed Test เมื่อเปิด URL /exec ในเบราเซอร์
 * Inject deployment URL ลง template เพื่อ auto-config โดยที่ผู้ใช้ไม่ต้องตั้ง Settings เอง
 */
function doGet(e) {
  const t = HtmlService.createTemplateFromFile('speedtest');
  t.scriptUrl = ScriptApp.getService().getUrl();
  return t.evaluate()
    .setTitle('WiFi Speed Test')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Handle POST requests from the frontend speed test page.
 */
function doPost(e) {
  try {
    let payload;
    if (e.postData && e.postData.contents) {
      payload = JSON.parse(e.postData.contents);
    } else {
      return jsonResponse({ ok: false, error: 'No data received' });
    }

    if (payload.action === 'saveSpeedTest') {
      const row = saveSpeedTestResult(payload.data);
      return jsonResponse({ ok: true, row: row });
    }

    if (payload.action === 'getSpeedTestHistory') {
      const data = getSpeedTestHistory(payload.limit || 50);
      return jsonResponse({ ok: true, data: data });
    }

    if (payload.action === 'getSpeedTestSummary') {
      const data = getSpeedTestSummary();
      return jsonResponse({ ok: true, data: data });
    }

    if (payload.action === 'ping') {
      return jsonResponse({ ok: true, pong: Date.now() });
    }

    return jsonResponse({ ok: false, error: 'Unknown action: ' + payload.action });

  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function jsonResponse(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ===================== DATA FUNCTIONS =====================

/**
 * เปิด spreadsheet ของ Speed Test (แยกจาก Asset Dashboard ใน Code.gs)
 */
let _speedTestSsCache = null;
function getSpeedTestSpreadsheet() {
  if (_speedTestSsCache) return _speedTestSsCache;
  try {
    _speedTestSsCache = SpreadsheetApp.openById(SPEEDTEST_SPREADSHEET_ID);
    return _speedTestSsCache;
  } catch (e) {
    throw new Error('Cannot open SpeedTest spreadsheet "' + SPEEDTEST_SPREADSHEET_ID + '": ' + e.message
      + '\n→ ตรวจสอบว่า Google account มีสิทธิ์เข้าถึง spreadsheet นี้');
  }
}

/**
 * Find the speed test sheet by GID within the SpeedTest spreadsheet.
 */
function getSpeedTestSheet() {
  const ss = getSpeedTestSpreadsheet();
  const sheets = ss.getSheets();
  for (let i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === SPEEDTEST_GID) return sheets[i];
  }
  throw new Error('SpeedTest sheet not found (gid=' + SPEEDTEST_GID + ')');
}

/**
 * Save a speed test result — appends a new row matching the existing columns.
 */
function saveSpeedTestResult(data) {
  const sheet = getSpeedTestSheet();
  const now = new Date();

  const row = [
    data.month || THAI_MONTHS[now.getMonth()],                           // เดือน
    data.dateStr || Utilities.formatDate(now, 'Asia/Bangkok', 'd/M/yyyy'), // วันที่
    data.location || '',                                                  // สถานที่ / จุดตรวจสอบ
    data.ssid || '',                                                      // ชื่อไวไฟ
    data.band || '2.4 G, 5 G',                                           // WIFI 2.4 G / 5 G
    data.download || 0,                                                   // ความเร็ว Download (Mbps)
    data.upload || 0,                                                     // ความเร็ว Upload (Mbps)
    data.ping || 0,                                                       // Ping (ms)
    data.signal || '',                                                    // Signal Strength (dBm)
    data.status || 'ปกติ',                                                 // สถานะ
    data.issue || '',                                                     // ปัญหาที่พบ
    data.fix || '',                                                       // การแก้ไข
    data.tester || '',                                                    // ผู้รับผิดชอบ
    data.note || 'ทดสอบผ่านเว็บ Speed Test'                                // หมายเหตุ
  ];

  sheet.appendRow(row);
  return sheet.getLastRow();
}

/**
 * Get speed test history from the existing sheet.
 */
function getSpeedTestHistory(limit) {
  const sheet = getSpeedTestSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const numRows = Math.min(limit || 50, lastRow - 1);
  const startRow = Math.max(2, lastRow - numRows + 1);
  const data = sheet.getRange(startRow, 1, numRows, SPEEDTEST_HEADERS.length).getValues();

  const results = [];
  for (let i = data.length - 1; i >= 0; i--) {
    results.push({
      month:    data[i][0],
      date:     data[i][1] instanceof Date
                  ? Utilities.formatDate(data[i][1], 'Asia/Bangkok', 'd/M/yyyy')
                  : String(data[i][1]),
      location: data[i][2],
      ssid:     data[i][3],
      band:     data[i][4],
      download: data[i][5],
      upload:   data[i][6],
      ping:     data[i][7],
      signal:   data[i][8],
      status:   data[i][9],
      issue:    data[i][10],
      fix:      data[i][11],
      tester:   data[i][12],
      note:     data[i][13]
    });
  }
  return results;
}

/**
 * Get average speed per SSID and per location — for dashboard.
 */
function getSpeedTestSummary() {
  const history = getSpeedTestHistory(500);
  const ssidMap = {};
  const locMap = {};

  history.forEach(function(h) {
    // Group by SSID
    const ssid = h.ssid || 'Unknown';
    if (!ssidMap[ssid]) ssidMap[ssid] = { dl: [], ul: [], ping: [], count: 0 };
    ssidMap[ssid].dl.push(Number(h.download) || 0);
    ssidMap[ssid].ul.push(Number(h.upload) || 0);
    ssidMap[ssid].ping.push(Number(h.ping) || 0);
    ssidMap[ssid].count++;

    // Group by location
    const loc = h.location || 'Unknown';
    if (!locMap[loc]) locMap[loc] = { dl: [], ul: [], ping: [], count: 0 };
    locMap[loc].dl.push(Number(h.download) || 0);
    locMap[loc].ul.push(Number(h.upload) || 0);
    locMap[loc].ping.push(Number(h.ping) || 0);
    locMap[loc].count++;
  });

  function summarize(map) {
    return Object.keys(map).map(function(key) {
      var d = map[key];
      return {
        name: key,
        count: d.count,
        avgDownload: (d.dl.reduce(function(a,b){return a+b;},0) / d.dl.length).toFixed(1),
        avgUpload: (d.ul.reduce(function(a,b){return a+b;},0) / d.ul.length).toFixed(1),
        avgPing: Math.round(d.ping.reduce(function(a,b){return a+b;},0) / d.ping.length)
      };
    });
  }

  return {
    bySSID: summarize(ssidMap),
    byLocation: summarize(locMap),
    totalTests: history.length
  };
}
