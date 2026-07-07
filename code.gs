// =========================================
// 🚀 BACK-END CODE: PERFORMANCE OPTIMIZED
// =========================================

// CONFIGURATION
const SPREADSHEETS = {
  2025: '1QR2OId8NiKFQA53_ihnQRJbgCwcCV5kUKLYvkXqDlpk',
  2026: '1OqGQ9bNV1CMQYyocRz_mF6p_naZ8HP7WiYhmijF8P3k'
};

const CACHE_EXPIRATION = 1800; // 30 minutes in seconds

// -----------------------------------------
// 🌐 WEB APP ENTRY POINT
// -----------------------------------------

function doGet(e) {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Inflight Demand Planning & Crew Performance Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// -----------------------------------------
// 🛠️ UTILITY FUNCTIONS
// -----------------------------------------

function safeParseNum(val) {
  if (typeof val === 'number') return val;
  if (!val) return 0;
  const parsed = parseFloat(String(val).replace(/[^0-9.-]+/g, ''));
  return isNaN(parsed) ? 0 : parsed;
}

function parseDisplayHours(timeStr) {
  if (timeStr === undefined || timeStr === null || String(timeStr).trim() === "") return 0;
  
  const str = String(timeStr).trim();
  
  // 1. If it has time format like "32:15:00" or "32:15"
  if (str.indexOf(':') !== -1) {
    const parts = str.split(':');
    if (parts.length >= 2) {
      const hours = parseInt(parts[0], 10) || 0;
      const minutes = parseInt(parts[1], 10) || 0;
      const seconds = parts.length > 2 ? (parseInt(parts[2], 10) || 0) : 0;
      return hours + (minutes / 60) + (seconds / 3600);
    }
  }
  
  // 2. If it's a number (serial time/duration fraction of a day) or raw numeric hours
  const num = parseFloat(str.replace(/[^0-9.-]+/g, ''));
  if (isNaN(num)) return 0;
  
  // If the number is small (e.g. < 15), it represents days in Sheet's time format, so multiply by 24.
  // If it's already a larger number (e.g. >= 15), it is already in hours (like 32.25).
  if (num < 15) {
    return num * 24;
  }
  return num;
}

// -----------------------------------------
// 📦 CHUNKED CACHING UTILITIES (Bypasses 100KB Limit)
// -----------------------------------------

function putLargeCache(key, value, expiration) {
  const cache = CacheService.getScriptCache();
  const chunkSize = 90000; 
  const numChunks = Math.ceil(value.length / chunkSize);
  
  const meta = { numChunks: numChunks };
  cache.put(key, JSON.stringify(meta), expiration);
  
  for (let i = 0; i < numChunks; i++) {
    const chunk = value.substring(i * chunkSize, (i + 1) * chunkSize);
    cache.put(key + '_chunk_' + i, chunk, expiration);
  }
}

function getLargeCache(key) {
  const cache = CacheService.getScriptCache();
  const metaStr = cache.get(key);
  if (!metaStr) return null;
  
  try {
    const meta = JSON.parse(metaStr);
    if (!meta || typeof meta.numChunks === 'undefined') return null;
    
    let value = '';
    for (let i = 0; i < meta.numChunks; i++) {
      const chunk = cache.get(key + '_chunk_' + i);
      if (!chunk) return null; 
      value += chunk;
    }
    return value;
  } catch (e) {
    return null;
  }
}

// -----------------------------------------
// ⚡ CORE DATA FETCHING (SHEETS API)
// -----------------------------------------

function fetchSheetDataAPI(spreadsheetId, range) {
  try {
    const response = Sheets.Spreadsheets.Values.get(spreadsheetId, range);
    return response.values || [];
  } catch (e) {
    throw new Error("ดึงข้อมูลจาก Sheets API ล้มเหลว (" + range + "): " + e.message);
  }
}

// -----------------------------------------
// 📊 DATA PROCESSING & FILTERS
// -----------------------------------------

function processWastageData(rawData) {
  const processed = [];
  for (let i = 0; i < rawData.length; i++) {
    const row = rawData[i];
    if (!row || !row[0] || row[0].trim() === "") continue; // Skip empty rows (no month)
    processed.push({
      month: row[0] || '',
      base: row[1] || '',
      flight: row[2] || '',
      sector: row[3] || '',
      menu: row[4] || '',
      wastageTHB: safeParseNum(row[5]),
      uplift: safeParseNum(row[6]),
      sold: safeParseNum(row[7]),
      remaining: safeParseNum(row[8])
    });
  }
  return processed;
}

function processHoursData(rawData) {
  const processed = [];
  for (let i = 0; i < rawData.length; i++) {
    const row = rawData[i];
    if (!row || !row[0] || row[0].trim() === "") continue; 
    processed.push({
      month: row[0] || '',
      base: row[1] || '',
      hours: parseDisplayHours(row[2])
    });
  }
  return processed;
}

function processCrewData(rawData) {
  const crewList = [];
  for (let i = 0; i < rawData.length; i++) {
    const row = rawData[i];
    if (!row[1] || row[1].trim() === "") continue; 
    
    crewList.push({
      staffId: row[1] || '',
      name: row[2] || '',
      position: row[3] || '',
      base: row[4] || '',
      hours: parseDisplayHours(row[17]),
      totalSales: safeParseNum(row[18]),
      salesPerHour: safeParseNum(row[19])
    });
  }
  return crewList;
}

/**
 * ดึงสรุปยอดขายลูกเรือรายฐานบินแบบย่อเพื่อคำนวณกราฟเปรียบเทียบใน Wastage โดยไม่ต้องโหลดตารางคนทั้งหมด
 */
function getBaseCrewSalesSummary(sheetId, yearStr) {
  const crewPerfTab = 'CrewPerformance' + yearStr;
  const rawData = fetchSheetDataAPI(sheetId, crewPerfTab + '!A2:T');
  const baseSales = {};
  for (let i = 0; i < rawData.length; i++) {
    const row = rawData[i];
    if (!row || !row[4]) continue;
    const base = row[4].trim();
    const sales = safeParseNum(row[18]);
    const hours = parseDisplayHours(row[17]);
    if (!baseSales[base]) baseSales[base] = { sales: 0, hours: 0 };
    baseSales[base].sales += sales;
    baseSales[base].hours += hours;
  }
  return baseSales;
}

// -----------------------------------------
// 🗑️ ON-DEMAND APIS
// -----------------------------------------

/**
 * ดึงข้อมูลเฉพาะความสูญเสีย (Wastage) และชั่วโมงบิน เพื่อลดขนาดข้อมูล
 */
function getWastageData(year) {
  const cacheKey = 'WASTAGE_V3_' + year;
  const cachedData = getLargeCache(cacheKey);
  if (cachedData) {
    return cachedData;
  }

  const sheetId = SPREADSHEETS[year];
  if (!sheetId) throw new Error("Invalid year requested: " + year);

  const yearStr = String(year);
  const apiDataTab = yearStr === '2026' ? 'API_Data_2026' : 'API_Data';
  const apiHoursTab = yearStr === '2026' ? 'API_Hours_2026' : 'API_Hours';

  const apiDataRaw = fetchSheetDataAPI(sheetId, apiDataTab + '!A2:I');
  const apiHoursRaw = fetchSheetDataAPI(sheetId, apiHoursTab + '!A2:C');
  const baseCrewSales = getBaseCrewSalesSummary(sheetId, yearStr);

  const result = {
    year: year,
    wastage: processWastageData(apiDataRaw),
    hours: processHoursData(apiHoursRaw),
    baseCrewSales: baseCrewSales
  };

  const stringified = JSON.stringify(result);
  try {
    putLargeCache(cacheKey, stringified, CACHE_EXPIRATION);
  } catch (e) {
    console.error("Cache put error: " + e.message);
  }
  return stringified;
}

/**
 * ดึงข้อมูลเฉพาะพนักงานต้อนรับ (Crew) เพื่อลดขนาดข้อมูล
 */
function getCrewData(year) {
  const cacheKey = 'CREW_V3_' + year;
  const cachedData = getLargeCache(cacheKey);
  if (cachedData) {
    return cachedData;
  }

  const sheetId = SPREADSHEETS[year];
  if (!sheetId) throw new Error("Invalid year requested: " + year);

  const yearStr = String(year);
  const crewPerfTab = 'CrewPerformance' + yearStr;

  const crewPerfRaw = fetchSheetDataAPI(sheetId, crewPerfTab + '!A2:T');

  const result = {
    year: year,
    crew: processCrewData(crewPerfRaw)
  };

  const stringified = JSON.stringify(result);
  try {
    putLargeCache(cacheKey, stringified, CACHE_EXPIRATION);
  } catch (e) {
    console.error("Cache put error: " + e.message);
  }
  return stringified;
}

// -----------------------------------------
// 📈 YOY COMPARISON APIS
// -----------------------------------------

/**
 * ดึงสรุปผลเปรียบเทียบข้ามปี เฉพาะฝั่ง Wastage
 */
function getYoYWastageData() {
  const cacheKey = 'YOY_WASTAGE_V3';
  const cached = getLargeCache(cacheKey);
  if (cached) return cached;

  const w2025 = JSON.parse(getWastageData(2025));
  const w2026 = JSON.parse(getWastageData(2026));

  const s25 = aggregateWastageSummary(w2025.wastage, w2025.hours, w2025.baseCrewSales);
  const s26 = aggregateWastageSummary(w2026.wastage, w2026.hours, w2026.baseCrewSales);

  const result = {
    y2025: s25,
    y2026: s26
  };

  const stringified = JSON.stringify(result);
  try {
    putLargeCache(cacheKey, stringified, CACHE_EXPIRATION);
  } catch (e) {
    console.error("Cache put error: " + e.message);
  }
  return stringified;
}

/**
 * ดึงสรุปผลเปรียบเทียบข้ามปี เฉพาะฝั่ง Crew Performance
 */
function getYoYCrewData() {
  const cacheKey = 'YOY_CREW_V3';
  const cached = getLargeCache(cacheKey);
  if (cached) return cached;

  const c2025 = JSON.parse(getCrewData(2025));
  const c2026 = JSON.parse(getCrewData(2026));

  const s25 = aggregateCrewSummary(c2025.crew);
  const s26 = aggregateCrewSummary(c2026.crew);

  const result = {
    y2025: s25,
    y2026: s26
  };

  const stringified = JSON.stringify(result);
  try {
    putLargeCache(cacheKey, stringified, CACHE_EXPIRATION);
  } catch (e) {
    console.error("Cache put error: " + e.message);
  }
  return stringified;
}

// -----------------------------------------
// 📊 AGGREGATORS FOR YOY
// -----------------------------------------

function aggregateWastageSummary(wastageData, hoursData, baseCrewSales) {
  let totalCost = 0;
  let totalUplift = 0;
  let totalSold = 0;

  let monthly = {};
  let base = {};
  let menu = {};
  let baseHours = {};

  for (let i = 0; i < wastageData.length; i++) {
    const w = wastageData[i];
    totalCost += w.wastageTHB;
    totalUplift += w.uplift;
    totalSold += w.sold;
    
    if (w.month) {
      if (!monthly[w.month]) monthly[w.month] = { cost: 0, uplift: 0, sold: 0 };
      monthly[w.month].cost += w.wastageTHB;
      monthly[w.month].uplift += w.uplift;
      monthly[w.month].sold += w.sold;
    }
    if (w.base) {
      if (!base[w.base]) base[w.base] = { cost: 0, uplift: 0, sold: 0 };
      base[w.base].cost += w.wastageTHB;
      base[w.base].uplift += w.uplift;
      base[w.base].sold += w.sold;
    }
    if (w.menu) {
      if (!menu[w.menu]) menu[w.menu] = { cost: 0, uplift: 0, sold: 0 };
      menu[w.menu].cost += w.wastageTHB;
      menu[w.menu].uplift += w.uplift;
      menu[w.menu].sold += w.sold;
    }
  }

  if (hoursData) {
    for (let i = 0; i < hoursData.length; i++) {
      const h = hoursData[i];
      if (h.base) {
        if (!baseHours[h.base]) baseHours[h.base] = 0;
        baseHours[h.base] += h.hours;
      }
    }
  }

  const wastagePercent = totalUplift > 0 ? ((totalUplift - totalSold) / totalUplift) * 100 : 0;

  return {
    totalCost: totalCost,
    totalUplift: totalUplift,
    totalSold: totalSold,
    wastagePercent: wastagePercent,
    monthly: monthly,
    base: base,
    menu: menu,
    baseHours: baseHours,
    baseCrewSales: baseCrewSales || {}
  };
}

function aggregateCrewSummary(crewData) {
  let totalSales = 0;
  let totalHours = 0;
  let crewBase = {};

  for (let i = 0; i < crewData.length; i++) {
    const c = crewData[i];
    totalSales += c.totalSales;
    totalHours += c.hours;
    if (c.base) {
      if (!crewBase[c.base]) crewBase[c.base] = { sales: 0, hours: 0, crewCount: 0 };
      crewBase[c.base].sales += c.totalSales;
      crewBase[c.base].hours += c.hours;
      crewBase[c.base].crewCount += 1;
    }
  }

  return {
    totalSales: totalSales,
    totalHours: totalHours,
    crewBase: crewBase
  };
}
