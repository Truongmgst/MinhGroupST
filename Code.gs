/**
 * MGST Web App (Google Apps Script)
 * - Tối ưu DS Khách hàng bằng sheet trung gian KHACH_HANG_INDEX
 * - Đảm bảo cơ chế giá app theo thời điểm hiệu lực
 * - Tương thích ngược với logic lưu trữ tháng hiện có
 */

const CFG = {
  SHEETS: {
    KHACH_HANG: 'KHACH_HANG',
    KHACH_HANG_INDEX: 'KHACH_HANG_INDEX',
    APP_GIA: 'APP_GIA',
    APP_GIA_LICH_SU: 'APP_GIA_LICH_SU'
  },
  CACHE_KEY: {
    INDEX_VERSION: 'kh_index_version',
    APP_PRICE_VERSION: 'app_price_version'
  },
  PAGE_SIZE_DEFAULT: 50,
  PAGE_SIZE_MAX: 300,
  TIME_ZONE: Session.getScriptTimeZone() || 'Asia/Ho_Chi_Minh'
};

const KH_INDEX_HEADERS = [
  'SOURCE_ROW',
  'CUSTOMER_ID',
  'CUSTOMER_NAME',
  'PHONE',
  'APP_NAME',
  'STATUS',
  'STAFF',
  'CREATED_AT',
  'UPDATED_AT',
  'AMOUNT',
  'SALARY_PRICE_AT_TIME'
];

const KH_SOURCE_MAP = {
  CUSTOMER_ID: ['CUSTOMER_ID', 'MA_KH', 'MÃ_KH', 'ID'],
  CUSTOMER_NAME: ['CUSTOMER_NAME', 'TEN_KH', 'TÊN_KH', 'HO_TEN', 'HỌ_TÊN'],
  PHONE: ['PHONE', 'SO_DIEN_THOAI', 'SĐT', 'SDT'],
  APP_NAME: ['APP_NAME', 'APP', 'TEN_APP', 'TÊN_APP'],
  STATUS: ['STATUS', 'TRANG_THAI', 'TRẠNG_THÁI'],
  STAFF: ['STAFF', 'NHAN_VIEN', 'NHÂN_VIÊN'],
  CREATED_AT: ['CREATED_AT', 'NGAY_TAO', 'NGÀY_TẠO', 'THOI_DIEM_PHAT_SINH'],
  UPDATED_AT: ['UPDATED_AT', 'NGAY_CAP_NHAT', 'NGÀY_CẬP_NHẬT'],
  AMOUNT: ['AMOUNT', 'SO_TIEN', 'SỐ_TIỀN', 'DOANH_THU']
};

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('MGST Admin')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(fileName) {
  return HtmlService.createHtmlOutputFromFile(fileName).getContent();
}

function healthCheck() {
  return {
    ok: true,
    timestamp: new Date().toISOString(),
    indexSheet: ensureKhachHangIndexSheet_().getName()
  };
}

function ensureKhachHangIndexSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CFG.SHEETS.KHACH_HANG_INDEX);
  if (!sh) {
    sh = ss.insertSheet(CFG.SHEETS.KHACH_HANG_INDEX);
    sh.getRange(1, 1, 1, KH_INDEX_HEADERS.length).setValues([KH_INDEX_HEADERS]);
    sh.setFrozenRows(1);
  }

  const currentLastCol = sh.getLastColumn();
  const headerRow = currentLastCol > 0
    ? sh.getRange(1, 1, 1, currentLastCol).getValues()[0]
    : [];

  KH_INDEX_HEADERS.forEach((h, idx) => {
    if (headerRow[idx] !== h) {
      sh.getRange(1, idx + 1).setValue(h);
    }
  });

  return sh;
}

function getHeaderMap_(headers, aliasesMap) {
  const normalized = headers.map(h => String(h || '').trim().toUpperCase());
  const map = {};
  Object.keys(aliasesMap).forEach(key => {
    const aliases = aliasesMap[key].map(v => String(v).trim().toUpperCase());
    map[key] = normalized.findIndex(h => aliases.indexOf(h) !== -1);
  });
  return map;
}

function normalizeDate_(value) {
  if (!value) return null;
  if (Object.prototype.toString.call(value) === '[object Date]') {
    return isNaN(value.getTime()) ? null : value;
  }
  const d = new Date(value);
  return isNaN(d.getTime()) ? null : d;
}

function toNumber_(value) {
  if (value === null || value === undefined || value === '') return 0;
  if (typeof value === 'number') return value;
  const n = Number(String(value).replace(/[^\d.-]/g, ''));
  return isNaN(n) ? 0 : n;
}

function getCellByMap_(row, map, key) {
  const idx = map[key];
  return idx >= 0 ? row[idx] : '';
}

function getKhachHangSourceSheet_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CFG.SHEETS.KHACH_HANG);
  if (!sh) throw new Error('Không tìm thấy sheet nguồn KHACH_HANG.');
  return sh;
}

function rebuildKhachHangIndex() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const source = getKhachHangSourceSheet_();
    const index = ensureKhachHangIndexSheet_();

    const lastRow = source.getLastRow();
    const lastCol = source.getLastColumn();
    if (lastRow < 2 || lastCol < 1) {
      clearDataRows_(index);
      bumpIndexVersion_();
      return { ok: true, rows: 0, message: 'Nguồn rỗng, index đã xóa dữ liệu cũ.' };
    }

    const all = source.getRange(1, 1, lastRow, lastCol).getValues();
    const headers = all[0];
    const map = getHeaderMap_(headers, KH_SOURCE_MAP);

    const payload = [];
    for (let r = 1; r < all.length; r++) {
      const row = all[r];
      const sourceRow = r + 1;
      const appName = String(getCellByMap_(row, map, 'APP_NAME') || '').trim();
      const createdAt = normalizeDate_(getCellByMap_(row, map, 'CREATED_AT'));
      const effectivePrice = getAppPriceAtTime_(appName, createdAt || new Date());

      payload.push([
        sourceRow,
        getCellByMap_(row, map, 'CUSTOMER_ID'),
        getCellByMap_(row, map, 'CUSTOMER_NAME'),
        getCellByMap_(row, map, 'PHONE'),
        appName,
        getCellByMap_(row, map, 'STATUS'),
        getCellByMap_(row, map, 'STAFF'),
        createdAt || '',
        normalizeDate_(getCellByMap_(row, map, 'UPDATED_AT')) || '',
        toNumber_(getCellByMap_(row, map, 'AMOUNT')),
        effectivePrice
      ]);
    }

    clearDataRows_(index);
    if (payload.length) {
      index.getRange(2, 1, payload.length, KH_INDEX_HEADERS.length).setValues(payload);
    }

    bumpIndexVersion_();
    return { ok: true, rows: payload.length };
  } finally {
    lock.releaseLock();
  }
}

function clearDataRows_(sheet) {
  const lr = sheet.getLastRow();
  if (lr > 1) {
    sheet.getRange(2, 1, lr - 1, Math.max(sheet.getLastColumn(), KH_INDEX_HEADERS.length)).clearContent();
  }
}

function bumpIndexVersion_() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(CFG.CACHE_KEY.INDEX_VERSION, String(Date.now()));
}

function bumpPriceVersion_() {
  const props = PropertiesService.getScriptProperties();
  props.setProperty(CFG.CACHE_KEY.APP_PRICE_VERSION, String(Date.now()));
}

function getIndexVersion_() {
  return PropertiesService.getScriptProperties().getProperty(CFG.CACHE_KEY.INDEX_VERSION) || '0';
}

function getPriceVersion_() {
  return PropertiesService.getScriptProperties().getProperty(CFG.CACHE_KEY.APP_PRICE_VERSION) || '0';
}

function maybeAutoBuildIndex_() {
  const index = ensureKhachHangIndexSheet_();
  if (index.getLastRow() < 2) {
    rebuildKhachHangIndex();
  }
}

function parseJsonSafely_(jsonText, fallback) {
  try {
    if (!jsonText) return fallback;
    return JSON.parse(jsonText);
  } catch (err) {
    return fallback;
  }
}

function getKhachHangList(params) {
  maybeAutoBuildIndex_();
  params = params || {};

  const page = Math.max(Number(params.page || 1), 1);
  const pageSize = Math.min(Math.max(Number(params.pageSize || CFG.PAGE_SIZE_DEFAULT), 1), CFG.PAGE_SIZE_MAX);
  const q = String(params.q || '').trim().toLowerCase();
  const app = String(params.app || '').trim().toLowerCase();
  const staff = String(params.staff || '').trim().toLowerCase();
  const status = String(params.status || '').trim().toLowerCase();

  const index = ensureKhachHangIndexSheet_();
  const lr = index.getLastRow();

  if (lr < 2) {
    return {
      data: [],
      total: 0,
      page,
      pageSize,
      stats: { total: 0, byApp: {}, byStatus: {} },
      versions: { index: getIndexVersion_(), price: getPriceVersion_() }
    };
  }

  const values = index.getRange(2, 1, lr - 1, KH_INDEX_HEADERS.length).getValues();

  const filtered = values.filter(row => {
    const rec = {
      id: String(row[1] || '').toLowerCase(),
      name: String(row[2] || '').toLowerCase(),
      phone: String(row[3] || '').toLowerCase(),
      app: String(row[4] || '').toLowerCase(),
      status: String(row[5] || '').toLowerCase(),
      staff: String(row[6] || '').toLowerCase()
    };

    if (q && !(rec.id.includes(q) || rec.name.includes(q) || rec.phone.includes(q))) return false;
    if (app && rec.app !== app) return false;
    if (staff && rec.staff !== staff) return false;
    if (status && rec.status !== status) return false;
    return true;
  });

  const total = filtered.length;
  const start = (page - 1) * pageSize;
  const data = filtered.slice(start, start + pageSize).map(r => ({
    sourceRow: r[0],
    customerId: r[1],
    customerName: r[2],
    phone: r[3],
    appName: r[4],
    status: r[5],
    staff: r[6],
    createdAt: r[7],
    updatedAt: r[8],
    amount: r[9],
    salaryPriceAtTime: r[10]
  }));

  return {
    data,
    total,
    page,
    pageSize,
    stats: buildFastStats_(filtered),
    versions: { index: getIndexVersion_(), price: getPriceVersion_() }
  };
}

function buildFastStats_(rows) {
  const byApp = {};
  const byStatus = {};
  rows.forEach(r => {
    const app = String(r[4] || 'N/A');
    const st = String(r[5] || 'N/A');
    byApp[app] = (byApp[app] || 0) + 1;
    byStatus[st] = (byStatus[st] || 0) + 1;
  });
  return {
    total: rows.length,
    byApp,
    byStatus
  };
}

function ensurePriceHistorySheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CFG.SHEETS.APP_GIA_LICH_SU);
  if (!sh) {
    sh = ss.insertSheet(CFG.SHEETS.APP_GIA_LICH_SU);
    sh.getRange(1, 1, 1, 6).setValues([[
      'APP_NAME',
      'PRICE',
      'EFFECTIVE_FROM',
      'UPDATED_BY',
      'UPDATED_AT',
      'NOTE'
    ]]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function addOrUpdateAppPrice(input) {
  input = input || {};
  const appName = String(input.appName || '').trim();
  const price = Number(input.price);
  const effectiveFrom = normalizeDate_(input.effectiveFrom || new Date());
  const updatedBy = String(input.updatedBy || 'system');
  const note = String(input.note || '');

  if (!appName) throw new Error('Thiếu tên app.');
  if (isNaN(price) || price < 0) throw new Error('Giá không hợp lệ.');
  if (!effectiveFrom) throw new Error('Thời điểm hiệu lực không hợp lệ.');

  const sh = ensurePriceHistorySheet_();
  sh.appendRow([appName, price, effectiveFrom, updatedBy, new Date(), note]);

  bumpPriceVersion_();
  rebuildKhachHangIndex();

  return {
    ok: true,
    appName,
    price,
    effectiveFrom: effectiveFrom.toISOString()
  };
}

function getPriceHistory(appName) {
  const sh = ensurePriceHistorySheet_();
  const lr = sh.getLastRow();
  if (lr < 2) return [];

  const vals = sh.getRange(2, 1, lr - 1, 6).getValues();
  return vals
    .filter(r => !appName || String(r[0]).trim().toLowerCase() === String(appName).trim().toLowerCase())
    .map(r => ({
      appName: r[0],
      price: r[1],
      effectiveFrom: r[2],
      updatedBy: r[3],
      updatedAt: r[4],
      note: r[5]
    }))
    .sort((a, b) => new Date(a.effectiveFrom).getTime() - new Date(b.effectiveFrom).getTime());
}

function getAppPriceAtTime_(appName, dateObj) {
  appName = String(appName || '').trim().toLowerCase();
  if (!appName) return 0;

  const targetTs = normalizeDate_(dateObj || new Date());
  if (!targetTs) return 0;

  const rows = getPriceHistory(appName);
  if (!rows.length) return 0;

  let chosen = null;
  const t = targetTs.getTime();
  rows.forEach(r => {
    const eff = normalizeDate_(r.effectiveFrom);
    if (!eff) return;
    if (eff.getTime() <= t) {
      if (!chosen || eff.getTime() > new Date(chosen.effectiveFrom).getTime()) {
        chosen = r;
      }
    }
  });

  if (!chosen) {
    // Nếu chưa tới mốc đầu tiên thì dùng giá sớm nhất để tương thích ngược.
    chosen = rows[0];
  }

  return toNumber_(chosen.price);
}

function previewSalaryPriceForCustomer(input) {
  input = input || {};
  return {
    appName: input.appName,
    createdAt: input.createdAt,
    salaryPrice: getAppPriceAtTime_(input.appName, normalizeDate_(input.createdAt || new Date()))
  };
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('MGST Tools')
    .addItem('Rebuild KHACH_HANG_INDEX', 'rebuildKhachHangIndex')
    .addItem('Đồng bộ index theo dữ liệu mới', 'syncKhachHangIndexIncremental')
    .addSeparator()
    .addItem('Chạy lưu trữ tháng (tương thích ngược)', 'runMonthlyArchiveCompat')
    .addToUi();
}

function onEdit(e) {
  try {
    if (!e || !e.range || !e.source) return;
    const sheet = e.range.getSheet();
    if (sheet.getName() !== CFG.SHEETS.KHACH_HANG) return;
    syncKhachHangIndexIncremental();
  } catch (err) {
    console.error(err);
  }
}

function syncKhachHangIndexIncremental() {
  // An toàn & ổn định: dùng rebuild toàn phần để tránh lệch dữ liệu.
  // Có thể nâng cấp incremental thực sự sau khi chốt schema nguồn.
  return rebuildKhachHangIndex();
}

function runMonthlyArchiveCompat() {
  // Không xóa logic cũ: cố gọi các hàm chốt tháng phổ biến nếu có.
  const candidates = [
    'autoArchiveMonthly',
    'runAutoArchiveMonthly',
    'chotThangTuDong',
    'archiveMonthlyData',
    'monthlyArchive'
  ];

  let called = null;
  for (var i = 0; i < candidates.length; i++) {
    const fnName = candidates[i];
    if (typeof this[fnName] === 'function') {
      this[fnName]();
      called = fnName;
      break;
    }
  }

  return {
    ok: true,
    called: called,
    note: called
      ? 'Đã chạy hàm lưu trữ tháng hiện có: ' + called
      : 'Không tìm thấy hàm lưu trữ tháng cũ theo tên mặc định. Không thay đổi dữ liệu.'
  };
}

function installTimeTriggers() {
  const handler = 'runMonthlyArchiveCompat';
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === handler);
  if (!exists) {
    ScriptApp.newTrigger(handler)
      .timeBased()
      .onMonthDay(1)
      .atHour(0)
      .create();
  }
  return { ok: true, installed: !exists };
}

function apiRouter(action, payloadJson) {
  const payload = typeof payloadJson === 'string' ? parseJsonSafely_(payloadJson, {}) : (payloadJson || {});

  switch (action) {
    case 'health': return healthCheck();
    case 'rebuild_index': return rebuildKhachHangIndex();
    case 'get_customers': return getKhachHangList(payload);
    case 'upsert_app_price': return addOrUpdateAppPrice(payload);
    case 'price_history': return getPriceHistory(payload.appName);
    case 'salary_preview': return previewSalaryPriceForCustomer(payload);
    case 'archive_monthly': return runMonthlyArchiveCompat();
    default:
      throw new Error('Action không hợp lệ: ' + action);
  }
}
