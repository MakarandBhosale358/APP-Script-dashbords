/**
 * EMPLOYEE PERFORMANCE DASHBOARD — HIGH-SPEED SERVER CODE (Code.gs v2.2 - Hybrid Apps Script + Vercel JSON/JSONP API)
 * Pre-aggregates & compresses 200,000+ rows into hidden sheet `_DashCache` + ScriptCache
 * so both the Google Web App and external Vercel frontend load in <1 second.
 */
const CONFIG = {
  SHEET_NAME: 'Data',
  CACHE_SHEET_NAME: '_DashCache',
  CACHE_KEY_PREFIX: 'EMP_PERF_V2_',
  CACHE_TTL_SEC: 21600, // 6 hours
  VERSION: '2.0',
  HEADER_ROW: 1
};

const COLS = {
  recordId: 'Record_ID', date: 'Review_Date', period: 'Review_Period',
  empId: 'Employee_ID', name: 'Employee_Name', gender: 'Gender', age: 'Age',
  dept: 'Department', desig: 'Designation', city: 'City', state: 'State', region: 'Region',
  tenure: 'Tenure_Years', etype: 'Employment_Type', mode: 'Work_Mode', mgr: 'Manager_Name',
  ctc: 'Annual_CTC_INR', rating: 'Performance_Rating', kpi: 'KPI_Score', att: 'Attendance_Pct',
  proj: 'Projects_Completed', train: 'Training_Hours', ot: 'Overtime_Hours', bonus: 'Bonus_INR',
  sat: 'Job_Satisfaction', promo: 'Promotion_Eligible', attr: 'Attrition_Flag'
};
const NUM = ['age', 'tenure', 'ctc', 'rating', 'kpi', 'att', 'proj', 'train', 'ot', 'bonus', 'sat'];
const REQUIRED = ['empId', 'name'];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Employee Dashboard')
    .addItem('⚡ Rebuild Fast Cache Now', 'rebuildAndAlert_')
    .addItem('⏱ Enable Hourly Auto-Refresh', 'installHourlyTrigger')
    .addItem('Open Web App URL', 'showDashboardInfo')
    .toUi();
}

function doGet(e) {
  try {
    const p = (e && e.parameter) || {};
    if (p.api === '1') {
      const force = p.refresh === '1';
      const data = getData(force);
      const jsonStr = JSON.stringify(data);

      if (p.callback && /^[a-zA-Z0-9_$.]+$/.test(p.callback)) {
        return ContentService
          .createTextOutput(p.callback + '(' + jsonStr + ');')
          .setMimeType(ContentService.MimeType.JAVASCRIPT);
      }

      return ContentService
        .createTextOutput(jsonStr)
        .setMimeType(ContentService.MimeType.JSON);
    }

    return HtmlService.createTemplateFromFile('Dashboard').evaluate()
      .setTitle('Employee Performance Dashboard')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    const errObj = { error: err.message || String(err) };
    if (e && e.parameter && e.parameter.api === '1') {
      const cb = e.parameter.callback;
      const body = (cb && /^[a-zA-Z0-9_$.]+$/.test(cb))
        ? cb + '(' + JSON.stringify(errObj) + ');'
        : JSON.stringify(errObj);
      return ContentService
        .createTextOutput(body)
        .setMimeType(cb ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
    }
    return HtmlService.createHtmlOutput('<h3>Dashboard error</h3><pre>' + err + '</pre>');
  }
}

function rebuildAndAlert_() {
  const t0 = Date.now();
  const d = rebuildDataCache();
  const sec = ((Date.now() - t0) / 1000).toFixed(2);
  SpreadsheetApp.getUi().alert(
    'Fast Cache Rebuilt in ' + sec + 's!\n\n' +
    'Rows Indexed: ' + d.rows.length.toLocaleString('en-IN') + '\n' +
    'Dashboard will now open in <1 second.'
  );
}

function installHourlyTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'rebuildDataCache') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('rebuildDataCache').timeBased().everyHours(1).create();
  SpreadsheetApp.getUi().alert('Hourly background refresh enabled!');
}

function showDashboardInfo() {
  const url = ScriptApp.getService().getUrl();
  SpreadsheetApp.getUi().alert(url ? 'Web App URL:\n\n' + url : 'Deploy as Web App first via Deploy > New deployment.');
}

function norm_(v) { return String(v || '').toLowerCase().replace(/[^a-z0-9]/g, ''); }

function num_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  if (v === null || v === undefined || v === '') return null;
  const s = String(v).replace(/[,₹\s%]/g, '');
  if (s === '') return null;
  const n = Number(s);
  return isFinite(n) ? n : null;
}

const MONTHS_MAP = { jan: '01', feb: '02', mar: '03', apr: '04', may: '05', jun: '06', jul: '07', aug: '08', sep: '09', oct: '10', nov: '11', dec: '12' };
const DATE_DAY_CACHE = new Map();

function fastIso_(v) {
  if (v instanceof Date) {
    const ms = v.getTime();
    if (isNaN(ms)) return '';
    const dayKey = (ms / 86400000) | 0;
    let cached = DATE_DAY_CACHE.get(dayKey);
    if (!cached) {
      const y = v.getFullYear();
      const m = v.getMonth() + 1;
      const d = v.getDate();
      cached = y + '-' + (m < 10 ? '0' + m : m) + '-' + (d < 10 ? '0' + d : d);
      DATE_DAY_CACHE.set(dayKey, cached);
    }
    return cached;
  }
  const s = String(v || '').trim();
  if (!s) return '';
  let m = /^(\d{4})-(\d{2})-(\d{2})/.exec(s);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = /^(\d{1,2})[-\/ ]([A-Za-z]{3})[A-Za-z]*[-\/ ](\d{4})$/.exec(s);
  if (m) {
    const mm = MONTHS_MAP[m[2].toLowerCase()];
    if (mm) return m[3] + '-' + mm + '-' + (m[1].length === 1 ? '0' + m[1] : m[1]);
  }
  m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/.exec(s);
  return m ? m[3] + '-' + (m[2].length === 1 ? '0' + m[2] : m[2]) + '-' + (m[1].length === 1 ? '0' + m[1] : m[1]) : '';
}

function getData(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const mem = readScriptCache_(cache);
    if (mem) return mem;

    const sheetCached = readSummarySheet_();
    if (sheetCached) {
      writeScriptCache_(cache, sheetCached);
      return sheetCached;
    }
  }
  return rebuildDataCache();
}

function rebuildDataCache() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) {
    throw new Error('Sheet tab "' + CONFIG.SHEET_NAME + '" not found. Tabs here: ' +
      ss.getSheets().map(s => '"' + s.getName() + '"').join(', ') + '. Change SHEET_NAME in CONFIG.');
  }

  const H = CONFIG.HEADER_ROW;
  const lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (lastRow <= H || lastCol === 0) throw new Error('The sheet has no data rows.');

  const vals = sh.getRange(H, 1, lastRow - H + 1, lastCol).getValues();
  const heads = vals[0].map(h => String(h).trim());
  const nh = heads.map(norm_);

  const idx = {}, missing = [];
  Object.keys(COLS).forEach(k => {
    const i = nh.indexOf(norm_(COLS[k]));
    if (i >= 0) idx[k] = i; else missing.push(COLS[k]);
  });

  const lost = REQUIRED.filter(k => idx[k] === undefined);
  if (lost.length) {
    throw new Error('Required column(s) not found: ' + lost.map(k => COLS[k]).join(', ') +
      '. Headers in the sheet: ' + heads.join(', '));
  }

  const keys = Object.keys(idx);
  const kLen = keys.length;
  const isNum = keys.map(k => NUM.indexOf(k) >= 0);
  const colPos = keys.map(k => idx[k]);
  const dict = {}, maps = {};
  keys.forEach((k, ki) => { if (!isNum[ki]) { dict[k] = []; maps[k] = new Map(); } });

  const tz = Session.getScriptTimeZone();
  const rows = [], rowNums = [];
  const cEmp = idx.empId, cName = idx.name;

  for (let i = 1; i < vals.length; i++) {
    const r = vals[i];
    if (!r[cEmp] && !r[cName]) continue;
    rowNums.push(H + i + 1);
    const outRow = new Array(kLen);
    for (let ki = 0; ki < kLen; ki++) {
      const k = keys[ki];
      const v = r[colPos[ki]];
      if (isNum[ki]) {
        let n = num_(v);
        if (k === 'att' && n !== null && n > 0 && n <= 1) n *= 100;
        outRow[ki] = n;
      } else {
        const text = k === 'date' ? fastIso_(v) : (v == null ? '' : String(v).trim());
        const m = maps[k];
        let id = m.get(text);
        if (id === undefined) {
          id = dict[k].length;
          dict[k].push(text);
          m.set(text, id);
        }
        outRow[ki] = id;
      }
    }
    rows.push(outRow);
  }

  const payload = {
    version: CONFIG.VERSION,
    sheet: ss.getName() + ' › ' + CONFIG.SHEET_NAME,
    keys: keys,
    dict: dict,
    rows: rows,
    rowNums: rowNums,
    missing: missing,
    updated: Utilities.formatDate(new Date(), tz, 'dd-MM-yyyy HH:mm:ss')
  };

  writeSummarySheet_(ss, payload);
  writeScriptCache_(CacheService.getScriptCache(), payload);
  return payload;
}

function writeSummarySheet_(ss, payload) {
  try {
    let cs = ss.getSheetByName(CONFIG.CACHE_SHEET_NAME);
    if (!cs) {
      cs = ss.insertSheet(CONFIG.CACHE_SHEET_NAME);
      cs.hideSheet();
    }
    const json = JSON.stringify(payload);
    const chunkLen = 45000;
    const rows = [];
    for (let i = 0; i < json.length; i += chunkLen) {
      rows.push([json.slice(i, i + chunkLen)]);
    }
    cs.clearContents();
    cs.getRange(1, 1, rows.length, 1).setValues(rows);
  } catch (e) {
    Logger.log('Cache sheet write skipped: ' + e.message);
  }
}

function readSummarySheet_() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const cs = ss.getSheetByName(CONFIG.CACHE_SHEET_NAME);
    if (!cs) return null;
    const lr = cs.getLastRow();
    if (lr < 1) return null;
    const json = cs.getRange(1, 1, lr, 1).getValues().map(r => r[0]).join('');
    if (!json) return null;
    const parsed = JSON.parse(json);
    return parsed && parsed.version === CONFIG.VERSION ? parsed : null;
  } catch (e) {
    return null;
  }
}

function writeScriptCache_(cache, payload) {
  try {
    const json = JSON.stringify(payload);
    const chunkSize = 90000;
    const chunks = Math.ceil(json.length / chunkSize);
    if (chunks > 35) return;
    const entries = {};
    entries[CONFIG.CACHE_KEY_PREFIX + 'META'] = String(chunks);
    for (let i = 0; i < chunks; i++) {
      entries[CONFIG.CACHE_KEY_PREFIX + 'C_' + i] = json.slice(i * chunkSize, (i + 1) * chunkSize);
    }
    cache.putAll(entries, CONFIG.CACHE_TTL_SEC);
  } catch (e) {}
}

function readScriptCache_(cache) {
  try {
    const meta = cache.get(CONFIG.CACHE_KEY_PREFIX + 'META');
    if (!meta) return null;
    const count = parseInt(meta, 10);
    const keys = [];
    for (let i = 0; i < count; i++) keys.push(CONFIG.CACHE_KEY_PREFIX + 'C_' + i);
    const map = cache.getAll(keys);
    let json = '';
    for (let i = 0; i < count; i++) {
      const part = map[CONFIG.CACHE_KEY_PREFIX + 'C_' + i];
      if (!part) return null;
      json += part;
    }
    return JSON.parse(json);
  } catch (e) {
    return null;
  }
}