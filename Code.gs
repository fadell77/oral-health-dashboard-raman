// ==================== MENU & GLOBAL CONSTANTS ====================
const SHEET_RAW = 'RawData';
const SHEET_SET = 'Settings';
const SHEET_IND = 'Indicators'; // ชื่อแผ่นงานตั้งค่าตัวชี้วัด

// ==================== UPLOAD DIALOG ====================
function showUploadDialog() {
  const html = HtmlService.createTemplateFromFile('Upload')
    .evaluate()
    .setWidth(480)
    .setHeight(540)
    .setTitle('Upload ไฟล์ CSV');
  SpreadsheetApp.getUi().showModalDialog(html, 'Upload ไฟล์ CSV');
}

// ==================== OPEN DASHBOARD ====================
function openDashboard() {
  const url = ScriptApp.getService().getUrl();
  const html = HtmlService.createHtmlOutput(
    `<script>window.open('${url}','_blank');google.script.host.close();</script>`
  );
  SpreadsheetApp.getUi().showModalDialog(html, 'กำลังเปิด Dashboard...');
}

// ==================== WEB APP ====================
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Dashboard')
    .setTitle('Dashboard ช่องปาก อำเภอรามัน')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ==================== GET SETTINGS ====================
function getSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_SET);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const result = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    result.push({
      shortName: String(row[0]).trim(),
      group: String(row[1]).trim(),
      code: String(row[2]).trim(),
      fullName: String(row[3]).trim()
    });
  }
  return result;
}

// ==================== MATCH UNIT NAME ====================
function normName(s) {
  return String(s).trim().replace(/\s+/g, ' ');
}

function matchUnitName(rawName, settings) {
  const cleaned  = normName(rawName);
  const withoutCode = normName(cleaned.replace(/^\d+:/, ''));

  for (const s of settings) {
    const codeMatch = cleaned.match(/^(\d+):/);
    if (codeMatch && s.code && codeMatch[1] === String(s.code).trim()) {
      return { shortName: s.shortName, group: s.group };
    }
    if (s.fullName) {
      const normFull = normName(s.fullName);
      if (normFull === cleaned || normFull === withoutCode) {
        return { shortName: s.shortName, group: s.group };
      }
    }
  }
  return { shortName: withoutCode || cleaned, group: 'ไม่ระบุ' };
}

// ==================== DETECT CSV TYPE ====================
function detectCsvType(headers) {
  const h = headers.map(x => String(x).toLowerCase().trim());
  if (h.includes('c') && h.includes('b') && h.includes('a')) {
    return 'cavity_free';
  }
  if (h.includes('target') && h.includes('result')) {
    return 'anc';
  }
  return 'unknown';
}

// ==================== DYNAMIC GET INDICATOR SETTINGS (ระบบค้นหาแบบยืดหยุ่นสูง) ====================
function getIndicatorSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // ป้องกันปัญหาตั้งชื่อชีต Indicators พิมพ์เล็กพิมพ์ใหญ่หรือมีเว้นวรรค
  let sheet = ss.getSheetByName(SHEET_IND);
  if (!sheet) {
    const sheets = ss.getSheets();
    const targetName = SHEET_IND.toLowerCase().trim();
    for (let i = 0; i < sheets.length; i++) {
      if (sheets[i].getName().toLowerCase().trim() === targetName) {
        sheet = sheets[i];
        break;
      }
    }
  }

  // ตัวชี้วัดเริ่มต้นกรณีแผ่นงาน Indicators ค้นหาไม่พบจริง ๆ เพื่อป้องกันระบบแครช
  const fallback = [
    { name: "20. ร้อยละของเด็กอายุ0-5 ปี ฟันดีไม่มีผุ Cavity Free", target: 80, svg: "", sortOrder: 1 },
    { name: "19.1 หญิงตั้งครรภ์ได้รับการตรวจสุขภาพช่องปากและขัดทำความสะอาดฟัน", target: 50, svg: "", sortOrder: 2 },
    { name: "17.5 เด็ก 0–2 ปี ผู้ปกครองได้รับการฝึกแปรงฟันแบบลงมือปฏิบัติ", target: 55, svg: "", sortOrder: 3 },
    { name: "18.2 เด็กอายุ 3 ปี ได้รับการตรวจสุขภาพช่องปาก", target: 50, svg: "", sortOrder: 4 },
    { name: "17.9 เด็ก 3-5 ปี เคลือบ/ทา ฟลูออไรด์เฉพาะที่", target: 60, svg: "", sortOrder: 5 },
    { name: "17.13 เด็ก 6–12 ปี ได้รับบริการทันตกรรม", target: 60, svg: "", sortOrder: 6 },
    { name: "18.5 เด็กอายุ 12 ปี ปราศจากฟันผุ", target: 74, svg: "", sortOrder: 7 },
    { name: "10. ผู้สูงอายุได้รับบริการส่งเสริมป้องกันทางทันตกรรม", target: 30, svg: "", sortOrder: 8 },
    { name: "17.16 ผู้ป่วยเบาหวาน ได้รับบริการทันตกรรม", target: 30, svg: "", sortOrder: 9 }
  ];

  if (!sheet) return fallback;
  
  try {
    const data = sheet.getDataRange().getValues();
    const result = [];
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue;
      result.push({
        name: String(row[0]).trim(),
        target: parseFloat(row[1]) || 50,
        svg: String(row[2] || '').trim(),
        sortOrder: parseFloat(row[3]) || 99
      });
    }
    return result.length > 0 ? result.sort((a, b) => a.sortOrder - b.sortOrder) : fallback;
  } catch (e) {
    return fallback;
  }
}

// ==================== PROCESS CSV (WITH OVERWRITE PREVENT DUPLICATES) ====================
function processCsv(csvText, month, indicator) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(SHEET_RAW);
  if (!rawSheet) throw new Error('ไม่พบ Sheet ชื่อ RawData');

  const settings = getSettings();
  const lines = csvText.replace(/\r/g, '').split('\n').filter(l => l.trim());
  if (lines.length < 2) throw new Error('ไฟล์ CSV ไม่มีข้อมูล');

  const headers = parseCsvLine(lines[0]);
  const csvType = detectCsvType(headers);
  if (csvType === 'unknown') throw new Error('ไม่สามารถระบุรูปแบบไฟล์ได้ (คอลัมน์ไม่ตรงเป้าหมาย)');

  const rows = [];

  for (let i = 1; i < lines.length; i++) {
    const cols = parseCsvLine(lines[i]);
    if (!cols[0] || cols[0].trim() === '') continue;

    const rawName = cols[0];
    const matched = matchUnitName(rawName, settings);

    let numB = '', numA = '', pct1 = '', pct2 = '';

    if (csvType === 'cavity_free') {
      numB = parseFloat(cols[1]) || 0;
      numA = parseFloat(cols[2]) || 0;
      pct1 = parseFloat(cols[3]) || 0;
      const numAA = parseFloat(cols[4]) || 0;
      pct2 = parseFloat(cols[5]) || 0;
      rows.push([
        month, indicator, matched.shortName,
        numB, numA, pct1, pct2, matched.group,
        numAA
      ]);
      continue;
    }

    if (csvType === 'anc') {
      numB = parseFloat(cols[1]) || 0;
      numA = parseFloat(cols[2]) || 0;
      pct1 = parseFloat(cols[3]) || 0;
      if (isNaN(numB) && isNaN(numA)) continue;
    }

    rows.push([
      month, indicator, matched.shortName,
      numB, numA, pct1, pct2, matched.group, ''
    ]);
  }

  if (rows.length === 0) throw new Error('ไม่พบข้อมูลที่ใช้ได้ในไฟล์');

  // --- ป้องกันข้อมูลซ้ำ ---
  const lastRow = rawSheet.getLastRow();
  let existingRowsDeleted = 0;
  let keptRows = [];

  if (lastRow > 1) {
    const allData = rawSheet.getRange(2, 1, lastRow - 1, 9).getValues();
    const normMonth = month.trim();
    const normIndicator = indicator.trim();
    
    for (let i = 0; i < allData.length; i++) {
      const rowMonth = String(allData[i][0]).trim();
      const rowIndicator = String(allData[i][1]).trim();
      
      if (rowMonth === normMonth && rowIndicator === normIndicator) {
        existingRowsDeleted++;
      } else {
        keptRows.push(allData[i]);
      }
    }
    
    if (existingRowsDeleted > 0) {
      rawSheet.getRange(2, 1, lastRow - 1, 9).clearContent();
      if (keptRows.length > 0) {
        rawSheet.getRange(2, 1, keptRows.length, 9).setValues(keptRows);
      }
    }
  }

  const currentLastRow = rawSheet.getLastRow();
  rawSheet.getRange(currentLastRow + 1, 1, rows.length, 9).setValues(rows);

  return { 
    success: true, 
    count: rows.length, 
    type: csvType,
    overwritten: existingRowsDeleted > 0,
    deletedCount: existingRowsDeleted
  };
}

function parseCsvLine(line) {
  const result = [];
  let cur = '', inQuote = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (ch === '"') {
      inQuote = !inQuote;
    } else if (ch === ',' && !inQuote) {
      result.push(cur.trim());
      cur = '';
    } else {
      cur += ch;
    }
  }
  result.push(cur.trim());
  return result;
}

// ==================== GET DASHBOARD DATA ====================
function getDashboardData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(SHEET_RAW);
  const indicatorSettings = getIndicatorSettings();

  if (!rawSheet || rawSheet.getLastRow() < 2) {
    return { rows: [], months: [], indicators: indicatorSettings };
  }

  const data = rawSheet.getDataRange().getValues();
  const rows = [];
  const monthSet = new Set();

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;
    const month = String(r[0]).trim();
    monthSet.add(month);
    rows.push({
      month: month,
      indicator: String(r[1]).trim(),
      unit: String(r[2]).trim(),
      numB: parseFloat(r[3]) || 0,
      numA: parseFloat(r[4]) || 0,
      pct1: parseFloat(r[5]) || 0,
      pct2: parseFloat(r[6]) || 0,
      group: String(r[7]).trim(),
      numAA: parseFloat(r[8]) || 0
    });
  }

  return {
    rows: rows,
    months: Array.from(monthSet),
    indicators: indicatorSettings
  };
}

// ==================== CLEAR RAWDATA ====================
function clearRawData() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.alert('ยืนยันการลบ', 'ต้องการลบข้อมูลทั้งหมดใน RawData ใช่ไหม?', ui.ButtonSet.YES_NO);
  if (res !== ui.Button.YES) return;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_RAW);
  if (sheet.getLastRow() > 1) {
    sheet.deleteRows(2, sheet.getLastRow() - 1);
  }
  ui.alert('ลบข้อมูลเรียบร้อยแล้ว');
}

// ==================== FIX NAMES & MIGRATE OLD INDICATORS ====================
function fixExistingNames() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rawSheet = ss.getSheetByName(SHEET_RAW);
  if (!rawSheet || rawSheet.getLastRow() < 2) {
    SpreadsheetApp.getUi().alert('ไม่มีข้อมูลใน RawData');
    return;
  }

  const settings = getSettings();
  const lastRow = rawSheet.getLastRow();
  
  const indicatorRange = rawSheet.getRange(2, 2, lastRow - 1, 1); 
  const nameRange = rawSheet.getRange(2, 3, lastRow - 1, 1);      
  const groupRange = rawSheet.getRange(2, 8, lastRow - 1, 1);     
  
  const indicatorValues = indicatorRange.getValues();
  const nameValues = nameRange.getValues();
  const groupValues = groupRange.getValues();

  let fixCount = 0;
  const newIndicators = [];
  const newNames = [];
  const newGroups = [];

  const indicatorMap = {
    "0-5 ฟันดีไม่มีผุ (Cavity Free)": "20. ร้อยละของเด็กอายุ0-5 ปี ฟันดีไม่มีผุ Cavity Free",
    "0-5 ฟันดีไม่มีผุ": "20. ร้อยละของเด็กอายุ0-5 ปี ฟันดีไม่มีผุ Cavity Free",
    "ANC ตรวจสุขภาพช่องปาก": "19.1 หญิงตั้งครรภ์ได้รับการตรวจสุขภาพช่องปากและขัดทำความสะอาดฟัน",
    "ANC ตรวจช่องปาก": "19.1 หญิงตั้งครรภ์ได้รับการตรวจสุขภาพช่องปากและขัดทำความสะอาดฟัน",
    "เด็ก 3-5 ปี เคลือบฟลูออไรด์": "17.9 เด็ก 3-5 ปี เคลือบ/ทา ฟลูออไรด์เฉพาะที่",
    "17.9 เด็ก 3-5 ปี เคลือบ/ทา ฟลูออไรด์เฉพาะที": "17.9 เด็ก 3-5 ปี เคลือบ/ทา ฟลูออไรด์เฉพาะที่",
    "เด็ก 3-5 ปี เคลือบ/ทา ฟลูออไรด์เฉพาะที": "17.9 เด็ก 3-5 ปี เคลือบ/ทา ฟลูออไรด์เฉพาะที่"
  };

  for (let i = 0; i < nameValues.length; i++) {
    const currentIndicator = String(indicatorValues[i][0]).trim();
    let updatedInd = currentIndicator;
    if (indicatorMap[currentIndicator]) {
      updatedInd = indicatorMap[currentIndicator];
      fixCount++;
    }
    newIndicators.push([updatedInd]);

    const currentName = String(nameValues[i][0]).trim();
    const matched = matchUnitName(currentName, settings);

    if (matched.shortName !== currentName || String(groupValues[i][0]).trim() !== matched.group) {
      fixCount++;
    }
    newNames.push([matched.shortName]);
    newGroups.push([matched.group]);
  }

  indicatorRange.setValues(newIndicators);
  nameRange.setValues(newNames);
  groupRange.setValues(newGroups);

  SpreadsheetApp.getUi().alert(`แก้ไขข้อมูลเรียบร้อยแล้ว!\nทำการปรับปรุง/แปลงชื่อตัวชี้วัดและหน่วยงานทั้งหมด ${fixCount} จุด จาก ${nameValues.length} แถว`);
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('📊 Dashboard ช่องปาก')
    .addItem('📁 Upload ไฟล์ CSV', 'showUploadDialog')
    .addItem('🌐 เปิด Dashboard', 'openDashboard')
    .addSeparator()
    .addItem('🔧 แก้ไขชื่อและจัดระเบียบตัวชี้วัดใน RawData', 'fixExistingNames')
    .addItem('🗑️ ลบข้อมูลทั้งหมดใน RawData', 'clearRawData')
    .addToUi();
}
