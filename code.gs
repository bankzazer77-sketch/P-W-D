/**
 * Procurement Workload & Fiscal Year Dashboard
 * Google Apps Script Backend (code.gs)
 * Spreadsheet ID: 1y49cXVNYn9b2GRvrbXfDAsZuxNUABxUP5j6ZnFO1OBs
 */

const SPREADSHEET_ID = '1y49cXVNYn9b2GRvrbXfDAsZuxNUABxUP5j6ZnFO1OBs';

const SHEET_NAMES = {
  SUMMARY: 'สรุปแผน 70 (Final)',
  PLAN_FINAL: 'แผนจัดซื้อ 70 (Final)',
  PLAN_URGENT: 'แผนจัดซื้อ 70 (เร่งด่วน)'
};

const CACHE_KEY = 'PROCUREMENT_DASHBOARD_DATA_V2';
const CACHE_TTL_SEC = 300; // 5 minutes

/**
 * Web App API Entrypoint
 * - ค่าเริ่มต้น: คืนค่าเป็น JSON สำหรับเรียกผ่าน fetch() จาก GitHub Pages (https://bankzazer77-sketch.github.io/P-W-D/)
 * - หากส่ง ?callback=fn จะคืนค่าเป็น JSONP
 * - หากส่ง ?mode=html จะเปิดหน้า index.html ผ่าน Google Apps Script โดยตรง
 */
function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};

  if (params.mode === 'html') {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Procurement Workload Dashboard — FY 2570')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  const forceRefresh = params.forceRefresh === 'true';
  var responsePayload;
  try {
    responsePayload = getDashboardData(forceRefresh);
  } catch (err) {
    responsePayload = {
      error: true,
      message: err && err.message ? err.message : String(err)
    };
  }

  const jsonText = JSON.stringify(responsePayload);

  if (params.callback) {
    const safeCallback = String(params.callback).replace(/[^a-zA-Z0-9_$.]/g, '');
    if (safeCallback) {
      return ContentService.createTextOutput(safeCallback + '(' + jsonText + ');')
        .setMimeType(ContentService.MimeType.JAVASCRIPT);
    }
  }

  return ContentService.createTextOutput(jsonText)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Main API called from client-side index.html
 * @param {boolean} forceRefresh - Bypass ScriptCache if true
 * @return {Object} Structured dashboard payload
 */
function getDashboardData(forceRefresh) {
  const cache = CacheService.getScriptCache();
  if (!forceRefresh) {
    const cached = cache.get(CACHE_KEY);
    if (cached) {
      try {
        return JSON.parse(cached);
      } catch (e) {
        // Ignore corrupt cache and rebuild
      }
    }
  }

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const summaryData = parseSummarySheet_(ss.getSheetByName(SHEET_NAMES.SUMMARY));
  const finalItems = parsePlanSheet_(ss.getSheetByName(SHEET_NAMES.PLAN_FINAL), 'final');
  const urgentItems = parsePlanSheet_(ss.getSheetByName(SHEET_NAMES.PLAN_URGENT), 'urgent');

  const allItems = finalItems.concat(urgentItems);

  // Build unique officer list (normalized)
  const officerSet = {};
  allItems.forEach(function (item) {
    if (item.officer) officerSet[item.officer] = true;
  });
  summaryData.plans.forEach(function (p) {
    if (p.officer) officerSet[p.officer] = true;
  });
  summaryData.workloadTable.forEach(function (w) {
    if (w.officer) officerSet[w.officer] = true;
  });

  const officers = Object.keys(officerSet).sort(function (a, b) {
    return a.localeCompare(b, 'th');
  });

  // Collect available Fiscal Years
  const fySet = {};
  allItems.forEach(function (item) {
    if (item.fiscalYear) fySet[item.fiscalYear] = true;
  });
  const fiscalYears = Object.keys(fySet).sort();

  const payload = {
    generatedAt: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'),
    spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/' + SPREADSHEET_ID + '/edit',
    officers: officers,
    fiscalYears: fiscalYears.length ? fiscalYears : ['2570'],
    summary: summaryData,
    finalItems: finalItems,
    urgentItems: urgentItems
  };

  // Cache if within 100KB UTF-8 byte limit per key
  try {
    const json = JSON.stringify(payload);
    if (Utilities.newBlob(json).getBytes().length < 95000) {
      cache.put(CACHE_KEY, json, CACHE_TTL_SEC);
    }
  } catch (e) {
    // Cache optional; ignore if payload exceeds cache size
  }

  return payload;
}

/**
 * Parse "สรุปแผน 70 (Final)" sheet
 */
function parseSummarySheet_(sheet) {
  if (!sheet) {
    return { plans: [], workloadTable: [], backlogTable: { months: [], rows: [] } };
  }

  const values = sheet.getDataRange().getValues();
  const plans = [];
  const workloadTable = [];
  const backlogMonths = [];
  const backlogRows = [];

  // 1. Parse main plan summary rows (rows index 2+, cols A..L)
  for (var r = 2; r < values.length; r++) {
    var row = values[r];
    var planNo = cleanStr_(row[0]);
    var planName = cleanStr_(row[1]);
    if (!planNo && !planName) continue;

    var rawMethod = cleanStr_(row[8]);
    var methodInfo = normalizeMethod_(rawMethod);
    var officerRaw = cleanStr_(row[11]);

    plans.push({
      planNo: planNo,
      planName: planName,
      itemCount: toNum_(row[2]),
      councilBudget: toNum_(row[3]),
      budget1Yr: toNum_(row[4]),
      budgetMultiYr: toNum_(row[5]),
      contractYears: cleanStr_(row[6]),
      budgetMgmt: cleanStr_(row[7]),
      rawMethod: rawMethod,
      methodKey: methodInfo.key,
      methodLabel: methodInfo.label,
      mainDept: cleanStr_(row[9]),
      subDept: cleanStr_(row[10]),
      officer: normalizeOfficer_(officerRaw),
      officerRaw: officerRaw
    });
  }

  // 2. Parse right-hand "คำนวณภาระงาน" table (col AC = index 28)
  // Row 1 (index 1) has headers, Rows 2..14 (index 2..14) have officer data
  for (var wr = 2; wr < Math.min(16, values.length); wr++) {
    var wRow = values[wr];
    var wOfficer = cleanStr_(wRow[28]);
    if (!wOfficer || wOfficer === 'รายชื่อ จนท' || wOfficer.indexOf('งานเบิก') !== -1) continue;

    workloadTable.push({
      officer: normalizeOfficer_(wOfficer),
      totalWorkload: toNum_(wRow[29]),
      planWorkload: toNum_(wRow[30]),
      contractPoWorkload: toNum_(wRow[31]),
      inspectionWorkload: toNum_(wRow[32]),
      ebiddingCount: toNum_(wRow[33]),
      selectionCount: toNum_(wRow[34]),
      specificCount: toNum_(wRow[35])
    });
  }

  // 3. Parse "งานเบิกคงค้าง 69+70" table (starts around row index 15-17)
  var backlogHeaderRow = -1;
  for (var br = 14; br < Math.min(25, values.length); br++) {
    if (cleanStr_(values[br][28]) === 'รายชื่อ จนท') {
      backlogHeaderRow = br;
      break;
    }
  }
  if (backlogHeaderRow !== -1) {
    var hdrRow = values[backlogHeaderRow];
    for (var c = 29; c < hdrRow.length; c++) {
      var mLabel = formatMonthHeader_(hdrRow[c]);
      if (mLabel) backlogMonths.push({ colIdx: c, label: mLabel });
    }
    for (var r2 = backlogHeaderRow + 1; r2 < values.length; r2++) {
      var bOfficer = cleanStr_(values[r2][28]);
      if (!bOfficer) break;
      var counts = backlogMonths.map(function (m) {
        return toNum_(values[r2][m.colIdx]);
      });
      backlogRows.push({
        officer: normalizeOfficer_(bOfficer),
        counts: counts
      });
    }
  }

  return {
    plans: plans,
    workloadTable: workloadTable,
    backlogTable: {
      months: backlogMonths.map(function (m) { return m.label; }),
      rows: backlogRows
    }
  };
}

/**
 * Parse "แผนจัดซื้อ 70 (Final)" or "แผนจัดซื้อ 70 (เร่งด่วน)"
 */
function parsePlanSheet_(sheet, sourceType) {
  if (!sheet) return [];
  const values = sheet.getDataRange().getValues();
  const items = [];

  for (var r = 1; r < values.length; r++) {
    var row = values[r];

    var planNo = cleanStr_(row[9]);     // J: เลขแผน 70
    var planName = cleanStr_(row[14]);  // O: ชื่อแผนงาน 70
    var itemName = cleanStr_(row[43]) || cleanStr_(row[15]); // AR: ชื่อในระบบ e-Phis 70 or P: ชื่อรายการ 69
    var officerRaw = cleanStr_(row[51]); // AZ: จนท.จัดซื้อ 70
    var rawMethod = cleanStr_(row[47]);  // AV: วิธีการจัดซื้อ
    var assignStatus = cleanStr_(row[53]); // BB: สถานะการจ่ายงาน (สูตร)

    // Skip completely empty template rows
    if (!planNo && !planName && !officerRaw && !rawMethod) continue;
    // Also skip unassigned rows with 0 workload and no method if sheet has thousands of blank formula rows
    var weight1 = toNum_(row[48]); // AW: แทนค่า
    var weight2 = toNum_(row[70]); // BS: แทนค่า 2
    var weight3 = toNum_(row[86]); // CI: แทนค่า 3
    var totalWeight = round2_(weight1 + weight2 + weight3);

    if (!officerRaw && !rawMethod && totalWeight === 0 && assignStatus !== 'จ่ายแล้ว') {
      continue;
    }

    var cancelStatus = sourceType === 'final' ? cleanStr_(row[140]) : '';
    var docStep = sourceType === 'urgent' ? cleanStr_(row[0]) : '';

    var isCancelled =
      rawMethod === 'ยกเลิก' ||
      assignStatus === 'ยกเลิก' ||
      cancelStatus === 'ยกเลิก' ||
      docStep === 'ยกเลิก';

    var isAssigned = assignStatus === 'จ่ายแล้ว' || (officerRaw !== '' && !isCancelled);
    var isActive = !isCancelled && isAssigned;

    // Determine completion milestone
    var hasSignedContract = isNonEmptyDateOrVal_(row[67]) || isNonEmptyDateOrVal_(row[68]); // BP ลงนามในสัญญา / BQ คณบดีลงนาม
    var hasWinner = isNonEmptyDateOrVal_(row[65]); // BN ประกาศผู้ชนะ
    var hasPurchaseReq = isNonEmptyDateOrVal_(row[58]); // BG รายงานขอซื้อ
    var hasAnnounced = isNonEmptyDateOrVal_(row[55]); // BD ประกาศแผน

    var stage = 'รอจ่ายงาน';
    if (isCancelled) {
      stage = 'ยกเลิก';
    } else if (hasSignedContract) {
      stage = 'ลงนามสัญญาแล้ว';
    } else if (hasWinner) {
      stage = 'ประกาศผู้ชนะแล้ว';
    } else if (hasPurchaseReq) {
      stage = 'รายงานขอซื้อแล้ว';
    } else if (hasAnnounced) {
      stage = 'ประกาศแผนแล้ว';
    } else if (isAssigned) {
      stage = 'อยู่ระหว่างดำเนินการ';
    }

    // Parse assignment date (BC: วันที่จ่าย) for Thai Fiscal Year & Quarter
    var assignDate = parseSheetDate_(row[54]);
    var fyInfo = getThaiFiscalQuarter_(assignDate);

    var methodInfo = normalizeMethod_(rawMethod);
    var budget = toNum_(row[28]); // AC: งบประมาณ 70 ที่ใช้ 1ปี/4ปี/5ปี (สูตร)

    items.push({
      id: sourceType + '_' + (r + 1),
      source: sourceType,
      planNo: planNo,
      planName: planName,
      itemName: itemName,
      mainDept: cleanStr_(row[3]),
      subDept: cleanStr_(row[4]),
      budget: budget,
      rawMethod: rawMethod,
      methodKey: methodInfo.key,
      methodLabel: methodInfo.label,
      isSubItem: methodInfo.isPlus,
      weight: totalWeight,
      officer: normalizeOfficer_(officerRaw),
      officerRaw: officerRaw,
      assignStatus: assignStatus || (isAssigned ? 'จ่ายแล้ว' : 'ยังไม่จ่าย'),
      assignDateStr: assignDate ? Utilities.formatDate(assignDate, 'Asia/Bangkok', 'yyyy-MM-dd') : '',
      fiscalYear: fyInfo.fiscalYear,
      quarter: fyInfo.quarter,
      stage: stage,
      docStep: docStep,
      isActive: isActive,
      isCancelled: isCancelled,
      hasWinner: hasWinner,
      isCompleted: hasSignedContract
    });
  }

  return items;
}

/**
 * Normalize the 7 Procurement Methods per specification:
 * 4.1 เจาะจง / เจาะจง+
 * 4.2 เจาะจง 79 วรรค 2
 * 4.3 เจาะจงเกิน 5 แสน / เจาะจงเกิน 5 แสน+
 * 4.4 คัดเลือก / คัดเลือก+
 * 4.5 เจาะจงสัญญา / เจาะจงสัญญา+
 * 4.6 เจาะจงเกิน 5 แสนสัญญา / เจาะจงเกิน 5 แสนสัญญา+
 * 4.7 e-bidding / e-bidding+
 */
function normalizeMethod_(raw) {
  if (!raw) return { key: 'other', label: 'ไม่ระบุวิธีซื้อ', isPlus: false };
  var s = raw.trim();
  var isPlus = s.indexOf('+') !== -1;
  var base = s.replace(/\+/g, '').trim();

  if (base === 'ยกเลิก') {
    return { key: 'cancelled', label: 'ยกเลิก', isPlus: false };
  }
  if (base.indexOf('79 วรรค 2') !== -1) {
    return { key: '4.2', label: '4.2 เจาะจง 79 วรรค 2', isPlus: isPlus };
  }
  if (base === 'เจาะจงเกิน 5 แสนสัญญา') {
    return { key: '4.6', label: '4.6 เจาะจงเกิน 5 แสนสัญญา', isPlus: isPlus };
  }
  if (base === 'เจาะจงเกิน 5 แสน') {
    return { key: '4.3', label: '4.3 เจาะจงเกิน 5 แสน', isPlus: isPlus };
  }
  if (base === 'เจาะจงสัญญา') {
    return { key: '4.5', label: '4.5 เจาะจงสัญญา', isPlus: isPlus };
  }
  if (base === 'เจาะจง') {
    return { key: '4.1', label: '4.1 เจาะจง', isPlus: isPlus };
  }
  if (base === 'คัดเลือก') {
    return { key: '4.4', label: '4.4 คัดเลือก', isPlus: isPlus };
  }
  if (base.toLowerCase() === 'e-bidding') {
    return { key: '4.7', label: '4.7 e-bidding', isPlus: isPlus };
  }
  return { key: 'other', label: s, isPlus: isPlus };
}

/**
 * Normalize officer name (e.g. strip "ชะลอ/" prefix if needed, or keep clean name)
 */
function normalizeOfficer_(raw) {
  if (!raw) return '';
  var s = raw.trim();
  if (s.indexOf('ชะลอ/') === 0) {
    return s.replace('ชะลอ/', '').trim();
  }
  return s;
}

/**
 * Compute Thai Government Fiscal Year & Quarter from a Date object
 * Q1: Oct - Dec (10-12) -> FY = ChristianYear + 544
 * Q2: Jan - Mar (1-3)   -> FY = ChristianYear + 543
 * Q3: Apr - Jun (4-6)   -> FY = ChristianYear + 543
 * Q4: Jul - Sep (7-9)   -> FY = ChristianYear + 543
 */
function getThaiFiscalQuarter_(dt) {
  if (!dt || !(dt instanceof Date) || isNaN(dt.getTime())) {
    return { fiscalYear: '', quarter: 'ไม่ระบุไตรมาส' };
  }
  var y = dt.getFullYear();
  // Handle Buddhist Era year if accidentally entered as 2569/2570
  if (y > 2400) y = y - 543;
  var m = dt.getMonth() + 1; // 1..12

  var fy, q;
  if (m >= 10) {
    fy = String(y + 544);
    q = 'Q1';
  } else if (m <= 3) {
    fy = String(y + 543);
    q = 'Q2';
  } else if (m <= 6) {
    fy = String(y + 543);
    q = 'Q3';
  } else {
    fy = String(y + 543);
    q = 'Q4';
  }
  return { fiscalYear: fy, quarter: q };
}

/**
 * Parse Date from Sheet cell (Date object or dd/MM/yyyy string)
 */
function parseSheetDate_(val) {
  if (!val) return null;
  if (val instanceof Date && !isNaN(val.getTime())) return val;
  var s = String(val).trim();
  if (!s || s === '-' || s === 'FALSE') return null;

  var parts = s.split(/[\/\-]/);
  if (parts.length === 3) {
    var p0 = parseInt(parts[0], 10);
    var p1 = parseInt(parts[1], 10);
    var p2 = parseInt(parts[2], 10);
    if (!isNaN(p0) && !isNaN(p1) && !isNaN(p2)) {
      if (p2 > 2400) p2 -= 543;
      // If p1 > 12, it's MM/dd/yyyy; otherwise default dd/MM/yyyy
      var day = p1 > 12 ? p1 : p0;
      var month = p1 > 12 ? p0 : p1;
      var d = new Date(p2, month - 1, day);
      if (!isNaN(d.getTime())) return d;
    }
  }
  var parsed = new Date(s);
  return isNaN(parsed.getTime()) ? null : parsed;
}

function formatMonthHeader_(val) {
  if (!val) return '';
  if (val instanceof Date && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, 'Asia/Bangkok', 'MM/yyyy');
  }
  return cleanStr_(val);
}

function isNonEmptyDateOrVal_(val) {
  if (!val) return false;
  if (val instanceof Date) return !isNaN(val.getTime());
  var s = String(val).trim();
  return s !== '' && s !== '-' && s !== 'FALSE' && s !== '0';
}

function cleanStr_(val) {
  if (val === null || val === undefined) return '';
  return String(val).replace(/\s+/g, ' ').trim();
}

function toNum_(val) {
  if (typeof val === 'number') return isNaN(val) ? 0 : val;
  if (!val) return 0;
  var s = String(val).replace(/,/g, '').trim();
  var n = parseFloat(s);
  return isNaN(n) ? 0 : n;
}

function round2_(n) {
  return Math.round(n * 100) / 100;
}
