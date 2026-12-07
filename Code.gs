/**
 * กพม.พล.-2 ระบบจัดเก็บรายได้กองทุนช่วยเหลือพระสังฆาธิการมรณภาพ จังหวัดพิษณุโลก (อำเภอวัดโบสถ์)
 * Google Apps Script Backend (Code.gs)
 *
 * วิธีใช้งาน:
 * 1. เปิด Google Sheet "กพม.พล.-2-ทะเบียนการจัดเก็บรายได้"
 * 2. ไปที่ ส่วนขยาย (Extensions) > Apps Script
 * 3. วางโค้ดนี้ในไฟล์ Code.gs และสร้างไฟล์ HTML ชื่อ Index.html แล้ววางโค้ดจาก Index.html
 * 4. กด Deploy > New deployment > Web app (Execute as: User accessing / Me)
 * 5. ชีท "นิตยภัต-2570" (แบบ นภ.3) จะถูกสร้างอัตโนมัติเมื่อเปิดแดชบอร์ดครั้งแรก
 *    หรือใช้เมนู กพม.พล. ระบบจัดเก็บ > นิตยภัต 2570: สร้าง/รีเซ็ตชีทจาก นภ.3
 */

const CONFIG = {
  SPREADSHEET_ID: '1jQGri23x-OGwWZ_1p2WuJ-0xbcK6XY4ZxSHiojfIZH4',
  FOLDER_ID: '1S8o8W4n5TR8VhhamEoSlr29vhiM78flt',
  QR_FILE_ID: '1Gz-tSzQa7KWfogZ8Dy8l-WtPybv95JtG',
  SHEET_NAME: '4-วัดโบสถ์',
  NIYAPHAT_SHEET_NAME: 'นิตยภัต-2570',
  NIYAPHAT_PAYMENT_SHEET_NAME: 'นิตยภัต-2570-บันทึกจ่าย',
  RECEIPT_SHEET_NAME: 'ทะเบียนใบสำคัญรับเงิน',
  LOG_SHEET_NAME: 'Log_การจัดเก็บ',
  HEADER_ROW: 8,
  SUBHEADER_ROW: 9,
  DATA_START_ROW: 10,
  TOTAL_COLS: 25, // A..Y
  FEE_START_COL: 8, // H
  FEE_COUNT: 7,     // H..N (cols 8..14)
  ROUND_START_COL: 15, // O
  ROUND_COUNT: 10,     // O..X (cols 15..24)
  SUM_COL: 25,         // Y
  DEFAULT_ROUND_AMOUNT: 500,
  DEFAULT_RECEIVER: 'เจ้าอธิการฐาปกรณ์ เขมจิตฺโต',
  DEFAULT_ADMIN_PIN: '2569',
  DEFAULT_STAFF_PIN: '2569'
};

const FEE_LABELS = [
  'ค่าสมัคร',
  'ค่าบำรุงรายปี 1',
  'ค่าสมัคร+บำรุง(สมัครใหม่)',
  'ค่าช่วยเหลือ(ครั้งแรก)',
  'ค่าบำรุงรายปี 2',
  'ค่าบำรุงรายปี 3',
  'ค่าบำรุงรายปี 4'
];

const THAI_MONTHS = [
  'มกราคม', 'กุมภาพันธ์', 'มีนาคม', 'เมษายน', 'พฤษภาคม', 'มิถุนายน',
  'กรกฎาคม', 'สิงหาคม', 'กันยายน', 'ตุลาคม', 'พฤศจิกายน', 'ธันวาคม'
];

/**
 * สร้างเมนูใน Google Sheets เมื่อเปิดไฟล์
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('กพม.พล. ระบบจัดเก็บ')
    .addItem('เปิดแดชบอร์ดระบบจัดเก็บ', 'openDashboardDialog')
    .addItem('ซ่อมแซมสูตรสรุปยอด (รวม)', 'repairSummaryFormulasMenu')
    .addItem('ตั้งรหัสเจ้าหน้าที่ (ชำระด่วน)', 'setStaffPinMenu')
    .addItem('ตั้งรหัส Admin (เปิด Google Sheet)', 'setAdminPinMenu')
    .addSeparator()
    .addItem('นิตยภัต 2570: สร้าง/รีเซ็ตชีทจาก นภ.3', 'setupNiyaphatSheetMenu')
    .addToUi();
}

function getStaffPin_() {
  const props = PropertiesService.getScriptProperties();
  let pin = props.getProperty('STAFF_PIN');
  if (!pin) {
    pin = CONFIG.DEFAULT_STAFF_PIN;
    props.setProperty('STAFF_PIN', pin);
  }
  return String(pin);
}

function setStaffPinMenu() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('ตั้งรหัสเจ้าหน้าที่', 'กรอกรหัสเจ้าหน้าที่ใหม่สำหรับปุ่ม "ชำระด่วน 500" (อย่างน้อย 4 ตัวอักษร):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const newPin = String(res.getResponseText() || '').trim();
  if (newPin.length < 4) {
    ui.alert('รหัสเจ้าหน้าที่ต้องมีอย่างน้อย 4 ตัวอักษร');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('STAFF_PIN', newPin);
  ui.alert('บันทึกรหัสเจ้าหน้าที่ใหม่เรียบร้อยแล้ว');
}

function verifyStaffPin(pin) {
  const p = String(pin || '').trim();
  if (p !== getStaffPin_() && p !== getAdminPin_()) {
    throw new Error('รหัสเจ้าหน้าที่ไม่ถูกต้อง');
  }
  return { ok: true };
}

function changeStaffPin(oldOrAdminPin, newPin) {
  const p = String(oldOrAdminPin || '').trim();
  if (p !== getStaffPin_() && p !== getAdminPin_()) {
    throw new Error('รหัสเดิมหรือรหัส Admin ไม่ถูกต้อง');
  }
  const cleanNew = String(newPin || '').trim();
  if (cleanNew.length < 4) {
    throw new Error('รหัสเจ้าหน้าที่ใหม่ต้องมีอย่างน้อย 4 ตัวอักษร');
  }
  PropertiesService.getScriptProperties().setProperty('STAFF_PIN', cleanNew);
  return { ok: true };
}

function getAdminPin_() {
  const props = PropertiesService.getScriptProperties();
  let pin = props.getProperty('ADMIN_PIN');
  if (!pin) {
    pin = CONFIG.DEFAULT_ADMIN_PIN;
    props.setProperty('ADMIN_PIN', pin);
  }
  return String(pin);
}

function setAdminPinMenu() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('ตั้งรหัส Admin', 'กรอกรหัส Admin ใหม่สำหรับเปิด Google Sheet จากหน้าเว็บ (อย่างน้อย 4 ตัวอักษร):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const newPin = String(res.getResponseText() || '').trim();
  if (newPin.length < 4) {
    ui.alert('รหัส Admin ต้องมีอย่างน้อย 4 ตัวอักษร');
    return;
  }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', newPin);
  ui.alert('บันทึกรหัส Admin ใหม่เรียบร้อยแล้ว');
}

function verifyAdminAndGetSheetUrl(pin) {
  const expected = getAdminPin_();
  if (String(pin || '').trim() !== expected) {
    throw new Error('รหัส Admin ไม่ถูกต้อง');
  }
  const ss = getSpreadsheet_();
  return {
    ok: true,
    spreadsheetUrl: ss.getUrl(),
    folderUrl: `https://drive.google.com/drive/folders/${CONFIG.FOLDER_ID}`
  };
}

function changeAdminPin(oldPin, newPin) {
  const expected = getAdminPin_();
  if (String(oldPin || '').trim() !== expected) {
    throw new Error('รหัส Admin เดิมไม่ถูกต้อง');
  }
  const cleanNew = String(newPin || '').trim();
  if (cleanNew.length < 4) {
    throw new Error('รหัส Admin ใหม่ต้องมีอย่างน้อย 4 ตัวอักษร');
  }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PIN', cleanNew);
  return { ok: true };
}

/**
 * เปิดแดชบอร์ดเป็นหน้าต่าง Modal ภายใน Google Sheets
 */
function openDashboardDialog() {
  const html = HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setWidth(1200)
    .setHeight(760);
  SpreadsheetApp.getUi().showModalDialog(html, 'ระบบจัดเก็บรายได้ กพม.พล.-2 · อำเภอวัดโบสถ์');
}

/**
 * Entry point สำหรับ Web App (รองรับทั้งหน้าเว็บและ ?action=api)
 */
function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : '';
  if (action === 'api') {
    const data = getDashboardData();
    return ContentService
      .createTextOutput(JSON.stringify(data))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('ระบบจัดเก็บรายได้ กพม.พล.-2 · อำเภอวัดโบสถ์')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * เปิด Spreadsheet (ใช้ Active ถ้าผูกกับไฟล์ หรือเปิดด้วย ID ถ้าเป็น Standalone)
 */
function getSpreadsheet_() {
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  return SpreadsheetApp.openById(CONFIG.SPREADSHEET_ID);
}

function getMainSheet_(ss) {
  return ss.getSheetByName(CONFIG.SHEET_NAME) || ss.getSheets()[0];
}

/**
 * หาแถวข้อมูลสุดท้ายและแถวสรุปยอดแบบไดนามิก
 */
function findSheetBounds_(sheet) {
  const lastRow = sheet.getLastRow();
  const colADisplay = sheet.getRange(1, 1, lastRow, 1).getDisplayValues();
  let summaryRow = -1;
  let lastDataRow = CONFIG.DATA_START_ROW - 1;

  for (let r = CONFIG.DATA_START_ROW; r <= lastRow; r++) {
    const val = String(colADisplay[r - 1][0] || '').trim();
    if (val.indexOf('สรุป') === 0) {
      summaryRow = r;
      break;
    }
    if (/^\d+$/.test(val)) {
      lastDataRow = r;
    }
  }
  return { lastDataRow, summaryRow };
}

/**
 * แปลงวันที่ปัจจุบันเป็นภาษาไทย (พ.ศ.)
 */
function formatThaiDate_(date) {
  const d = date || new Date();
  const day = d.getDate();
  const month = THAI_MONTHS[d.getMonth()];
  const yearBE = d.getFullYear() + 543;
  return `${day} ${month} ${yearBE}`;
}

/**
 * แปลงค่าในเซลล์เป็นตัวเลข หรือข้อความสถานะ หรือ null
 */
function parseCellValue_(raw, disp) {
  if (raw === '' || raw === null || raw === undefined) return null;
  if (typeof raw === 'number' && !isNaN(raw)) return raw;
  const s = String(disp !== undefined ? disp : raw).replace(/,/g, '').trim();
  if (!s || s === '-') return null;
  const n = Number(s);
  return isNaN(n) ? s : n;
}

/**
 * ดึงข้อมูลทั้งหมดสำหรับหน้า Dashboard
 */
function getDashboardData() {
  const ss = getSpreadsheet_();
  const sheet = getMainSheet_(ss);
  const { lastDataRow, summaryRow } = findSheetBounds_(sheet);

  const asOfText = String(sheet.getRange('B7').getDisplayValue() || '').trim() || formatThaiDate_(new Date());
  const headerRow = sheet.getRange(CONFIG.HEADER_ROW, 1, 1, CONFIG.TOTAL_COLS).getDisplayValues()[0];
  const subHeaderRow = sheet.getRange(CONFIG.SUBHEADER_ROW, 1, 1, CONFIG.TOTAL_COLS).getDisplayValues()[0];

  const roundMeta = [];
  for (let i = 0; i < CONFIG.ROUND_COUNT; i++) {
    const colIdx = CONFIG.ROUND_START_COL - 1 + i;
    const rawDate = String(subHeaderRow[colIdx] || '').trim();
    roundMeta.push({
      index: i + 1,
      label: String(headerRow[colIdx] || `ครั้งที่ ${i + 1}`).trim(),
      date: !rawDate || rawDate.indexOf('.....') !== -1 ? 'อยู่ระหว่างดำเนินการ / ไม่ระบุวันที่' : rawDate
    });
  }

  const members = [];
  if (lastDataRow >= CONFIG.DATA_START_ROW) {
    const numRows = lastDataRow - CONFIG.DATA_START_ROW + 1;
    const range = sheet.getRange(CONFIG.DATA_START_ROW, 1, numRows, CONFIG.TOTAL_COLS);
    const values = range.getValues();
    const displayValues = range.getDisplayValues();

    for (let i = 0; i < numRows; i++) {
      const rowNum = CONFIG.DATA_START_ROW + i;
      const valRow = values[i];
      const dispRow = displayValues[i];
      const id = String(dispRow[0] || '').trim();
      if (!id || !/^\d+$/.test(id)) continue;

      const fees = [];
      for (let f = 0; f < CONFIG.FEE_COUNT; f++) {
        const c = CONFIG.FEE_START_COL - 1 + f;
        fees.push(parseCellValue_(valRow[c], dispRow[c]));
      }

      const rounds = [];
      let status = 'คงอยู่';
      let statusRound = null;
      for (let r = 0; r < CONFIG.ROUND_COUNT; r++) {
        const c = CONFIG.ROUND_START_COL - 1 + r;
        const parsed = parseCellValue_(valRow[c], dispRow[c]);
        rounds.push(parsed);
        if (typeof parsed === 'string') {
          status = parsed;
          statusRound = r + 1;
        }
      }

      const feeTotal = fees.reduce((acc, v) => acc + (typeof v === 'number' ? v : 0), 0);
      const roundTotal = rounds.reduce((acc, v) => acc + (typeof v === 'number' ? v : 0), 0);
      const calcTotal = feeTotal + roundTotal;
      const sheetTotal = parseCellValue_(valRow[CONFIG.SUM_COL - 1], dispRow[CONFIG.SUM_COL - 1]);

      members.push({
        rowNum,
        id,
        cohort: '25' + id.slice(-2),
        name: String(dispRow[1] || '').trim(),
        alias: String(dispRow[2] || '').trim(),
        wat: String(dispRow[3] || '').trim(),
        tambon: String(dispRow[4] || '').trim(),
        amphoe: String(dispRow[5] || '').trim(),
        phone: String(dispRow[6] || '').trim() || '-',
        fees,
        rounds,
        feeTotal,
        roundTotal,
        total: typeof sheetTotal === 'number' ? sheetTotal : calcTotal,
        calcTotal,
        status,
        statusRound
      });
    }
  }

  return {
    meta: {
      code: 'กพม.พล.-2',
      title: 'บัญชีการจัดเก็บรายได้กองทุนช่วยเหลือพระสังฆาธิการมรณภาพ จังหวัดพิษณุโลก',
      subtitle: 'ประจำปี 2569 (อำเภอวัดโบสถ์)',
      asOfText,
      lastUpdated: Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm'),
      sheetLocked: true,
      folderUrl: `https://drive.google.com/drive/folders/${CONFIG.FOLDER_ID}`,
      summaryRow,
      lastDataRow
    },
    feeMeta: FEE_LABELS,
    roundMeta,
    members,
    receipts: getReceipts_(ss, 100),
    recentLogs: getRecentLogs_(ss, 25),
    driveFiles: listDriveFiles_(),
    qrDataUri: getQrDataUri_(),
    niyaphat: getNiyaphatData_(ss)
  };
}

/**
 * บันทึกชำระด่วน (เฉพาะเจ้าหน้าที่ที่ยืนยันรหัสผ่านแล้วเท่านั้น)
 */
function recordQuickPayment(payload) {
  const pin = String((payload && payload.staffPin) || '').trim();
  if (pin !== getStaffPin_() && pin !== getAdminPin_()) {
    throw new Error('ไม่มีสิทธิ์ใช้งาน: เฉพาะเจ้าหน้าที่เท่านั้น กรุณายืนยันรหัสเจ้าหน้าที่');
  }
  return recordPayment(payload);
}

/**
 * บันทึกหรือแก้ไขยอดชำระเงิน + ออก/บันทึกใบสำคัญรับเงินลงใน Google Sheet โดยตรง
 * @param {Object} payload {
 *   memberId, type: 'round'|'fee', index: 1..10 หรือ 1..7, amount: number|null,
 *   receiptNo?: string, paymentDate?: string, paymentMethod?: string,
 *   receiver?: string, note?: string,
 *   slipBase64?: string, slipName?: string, slipMime?: string
 * }
 */
function recordPayment(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!payload || !payload.memberId) throw new Error('ไม่พบรหัสสมาชิก');

    const ss = getSpreadsheet_();
    const sheet = getMainSheet_(ss);
    const { lastDataRow, summaryRow } = findSheetBounds_(sheet);
    const rowNum = findMemberRow_(sheet, lastDataRow, payload.memberId);
    if (rowNum === -1) throw new Error(`ไม่พบรหัสสมาชิก ${payload.memberId} ในตาราง`);

    const col = resolveTargetColumn_(payload.type, Number(payload.index));
    const currentRowValues = sheet.getRange(rowNum, CONFIG.ROUND_START_COL, 1, CONFIG.ROUND_COUNT).getDisplayValues()[0];
    const hasInactive = currentRowValues.some(v => v === 'มรณภาพ' || v === 'ลาออก');
    if (hasInactive && payload.amount !== null && payload.amount !== '') {
      throw new Error('สมาชิกนี้มีสถานะ มรณภาพ หรือ ลาออก แล้ว ไม่สามารถบันทึกยอดชำระเพิ่มได้');
    }

    const memberDisp = sheet.getRange(rowNum, 1, 1, 6).getDisplayValues()[0];
    const memberName = `${memberDisp[1]} ${memberDisp[2]}`.trim();
    const wat = String(memberDisp[3] || '').trim();
    const tambon = String(memberDisp[4] || '').trim();
    const itemLabel = payload.type === 'fee'
      ? FEE_LABELS[Number(payload.index) - 1]
      : `ครั้งที่ ${Number(payload.index)}`;

    const cell = sheet.getRange(rowNum, col);
    if (payload.type === 'round' && Number(payload.index) >= 1 && Number(payload.index) <= 9) {
      const existingVal = parseCellValue_(cell.getValue(), cell.getDisplayValue());
      if (typeof existingVal === 'number' && existingVal > 0) {
        throw new Error(`ครั้งที่ ${payload.index} ชำระแล้ว (${existingVal} บาท) ระบบล็อกไม่ให้แก้ไขหรือล้างยอด`);
      }
    }
    let savedReceipt = null;

    if (payload.amount === null || payload.amount === '' || payload.amount === undefined) {
      cell.clearContent();
      cell.clearNote();
    } else {
      const amt = Number(payload.amount);
      if (isNaN(amt) || amt < 0) throw new Error('จำนวนเงินไม่ถูกต้อง');
      cell.setValue(amt);

      const receiptNo = String(payload.receiptNo || '').trim() || generateNextReceiptNo_(ss);
      const paymentDate = String(payload.paymentDate || '').trim() || formatThaiDate_(new Date());
      const paymentMethod = String(payload.paymentMethod || 'เงินสด').trim();
      const receiver = String(payload.receiver || CONFIG.DEFAULT_RECEIVER).trim();
      const noteText = String(payload.note || '').trim();
      const slipUrl = saveSlipToDriveIfPresent_(payload, receiptNo);

      cell.setNote(
        `ใบสำคัญรับเงิน: ${receiptNo}\nวันที่ชำระ: ${paymentDate}\nช่องทาง: ${paymentMethod}\nผู้รับเงิน: ${receiver}` +
        (noteText ? `\nหมายเหตุ: ${noteText}` : '') +
        (slipUrl ? `\nหลักฐาน: ${slipUrl}` : '')
      );

      savedReceipt = appendReceiptRow_(ss, {
        receiptNo,
        paymentDate,
        memberId: String(payload.memberId).trim(),
        memberName,
        wat,
        tambon,
        itemLabel,
        amount: amt,
        paymentMethod,
        receiver,
        note: noteText,
        slipUrl
      });
    }

    // ตรวจสอบ/อัปเดตสูตรรวมในคอลัมน์ Y และแถวสรุป
    sheet.getRange(rowNum, CONFIG.SUM_COL).setFormula(`=SUM(H${rowNum}:X${rowNum})`);
    if (summaryRow > lastDataRow) {
      updateSummaryRowFormulas_(sheet, lastDataRow, summaryRow);
    }

    // อัปเดตวันที่ "ข้อมูล ณ"
    sheet.getRange('B7').setValue(formatThaiDate_(new Date()));

    // บันทึกประวัติลงชีท Log
    appendAuditLog_(ss, {
      action: payload.amount === null || payload.amount === '' ? 'ล้างยอดชำระ' : 'บันทึกใบสำคัญรับเงิน/ชำระ',
      memberId: payload.memberId,
      memberName,
      item: itemLabel,
      amount: payload.amount === null || payload.amount === '' ? 0 : Number(payload.amount),
      note: savedReceipt
        ? `${savedReceipt.receiptNo} · ${savedReceipt.paymentMethod}${savedReceipt.note ? ' · ' + savedReceipt.note : ''}`
        : (payload.note || '')
    });

    SpreadsheetApp.flush();
    const res = getDashboardData();
    res.savedReceipt = savedReceipt;
    return res;
  } finally {
    lock.releaseLock();
  }
}

/**
 * อัปเดตสถานะสมาชิก (คงอยู่ / มรณภาพ / ลาออก) ที่รอบที่ระบุ
 */
function updateMemberStatus(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const sheet = getMainSheet_(ss);
    const { lastDataRow } = findSheetBounds_(sheet);
    const rowNum = findMemberRow_(sheet, lastDataRow, payload.memberId);
    if (rowNum === -1) throw new Error(`ไม่พบรหัสสมาชิก ${payload.memberId}`);

    const roundIdx = Number(payload.roundIndex || 10);
    if (roundIdx < 1 || roundIdx > CONFIG.ROUND_COUNT) throw new Error('ลำดับครั้งไม่ถูกต้อง');
    const col = CONFIG.ROUND_START_COL + roundIdx - 1;

    if (payload.status === 'คงอยู่') {
      // ล้างข้อความ มรณภาพ/ลาออก ในแถว
      const rowRange = sheet.getRange(rowNum, CONFIG.ROUND_START_COL, 1, CONFIG.ROUND_COUNT);
      const vals = rowRange.getDisplayValues()[0];
      vals.forEach((v, idx) => {
        if (v === 'มรณภาพ' || v === 'ลาออก') {
          sheet.getRange(rowNum, CONFIG.ROUND_START_COL + idx).clearContent();
        }
      });
    } else if (payload.status === 'มรณภาพ' || payload.status === 'ลาออก') {
      sheet.getRange(rowNum, col).setValue(payload.status);
    } else {
      throw new Error('สถานะต้องเป็น คงอยู่, มรณภาพ หรือ ลาออก');
    }

    sheet.getRange('B7').setValue(formatThaiDate_(new Date()));
    const memberName = `${sheet.getRange(rowNum, 2).getDisplayValue()} ${sheet.getRange(rowNum, 3).getDisplayValue()}`.trim();
    appendAuditLog_(ss, {
      action: 'เปลี่ยนสถานะ',
      memberId: payload.memberId,
      memberName,
      item: `ครั้งที่ ${roundIdx}`,
      amount: 0,
      note: payload.status
    });

    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

/**
 * เพิ่มสมาชิกใหม่ลงในตาราง (แทรกก่อนแถวสรุปยอด พร้อมคงสูตร SUM ทั้งแถวและคอลัมน์)
 */
function addMember(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!payload || !payload.id || !payload.name) {
      throw new Error('กรุณาระบุเลขที่สมาชิกและรายนาม');
    }
    const ss = getSpreadsheet_();
    const sheet = getMainSheet_(ss);
    const { lastDataRow, summaryRow } = findSheetBounds_(sheet);
    if (findMemberRow_(sheet, lastDataRow, payload.id) !== -1) {
      throw new Error(`เลขที่สมาชิก ${payload.id} มีอยู่ในระบบแล้ว`);
    }

    const insertRow = lastDataRow + 1;
    if (summaryRow > 0 && insertRow >= summaryRow) {
      sheet.insertRowBefore(summaryRow);
    }

    const newRow = new Array(CONFIG.TOTAL_COLS).fill('');
    newRow[0] = String(payload.id).trim();
    newRow[1] = String(payload.name).trim();
    newRow[2] = String(payload.alias || '').trim();
    newRow[3] = String(payload.wat || '').trim();
    newRow[4] = String(payload.tambon || '').trim();
    newRow[5] = String(payload.amphoe || 'วัดโบสถ์').trim();
    newRow[6] = String(payload.phone || '-').trim();
    // สมัครใหม่: ค่าสมัคร+บำรุง (Col J = idx 9) และ ค่าช่วยเหลือครั้งแรก (Col K = idx 10)
    newRow[9] = payload.signupFee !== undefined ? Number(payload.signupFee) : 500;
    newRow[10] = payload.firstHelpFee !== undefined ? Number(payload.firstHelpFee) : 500;

    sheet.getRange(insertRow, 1, 1, CONFIG.TOTAL_COLS).setValues([newRow]);
    sheet.getRange(insertRow, 7).setNumberFormat('@'); // เก็บเบอร์โทรเป็น Text รักษาเลข 0 นำหน้า
    sheet.getRange(insertRow, CONFIG.SUM_COL).setFormula(`=SUM(H${insertRow}:X${insertRow})`);

    const updatedBounds = findSheetBounds_(sheet);
    if (updatedBounds.summaryRow > updatedBounds.lastDataRow) {
      updateSummaryRowFormulas_(sheet, updatedBounds.lastDataRow, updatedBounds.summaryRow);
    }

    sheet.getRange('B7').setValue(formatThaiDate_(new Date()));
    appendAuditLog_(ss, {
      action: 'เพิ่มสมาชิกใหม่',
      memberId: newRow[0],
      memberName: `${newRow[1]} ${newRow[2]}`.trim(),
      item: newRow[3],
      amount: (Number(newRow[9]) || 0) + (Number(newRow[10]) || 0),
      note: `ต.${newRow[4]}`
    });

    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

/**
 * อัปเดตวันที่จัดเก็บของครั้งที่ 1..10 ในแถวที่ 9
 */
function updateRoundDate(roundIndex, dateStr) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const idx = Number(roundIndex);
    if (idx < 1 || idx > CONFIG.ROUND_COUNT) throw new Error('ลำดับครั้งไม่ถูกต้อง');
    const ss = getSpreadsheet_();
    const sheet = getMainSheet_(ss);
    const col = CONFIG.ROUND_START_COL + idx - 1;
    sheet.getRange(CONFIG.SUBHEADER_ROW, col).setNumberFormat('@').setValue(String(dateStr || '').trim());
    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

/**
 * ซ่อมแซมสูตร SUM ทั้งคอลัมน์ Y และแถวสรุปการจัดเก็บรายได้
 */
function repairSummaryFormulasMenu() {
  const ss = getSpreadsheet_();
  const sheet = getMainSheet_(ss);
  const { lastDataRow, summaryRow } = findSheetBounds_(sheet);
  for (let r = CONFIG.DATA_START_ROW; r <= lastDataRow; r++) {
    sheet.getRange(r, CONFIG.SUM_COL).setFormula(`=SUM(H${r}:X${r})`);
  }
  if (summaryRow > lastDataRow) {
    updateSummaryRowFormulas_(sheet, lastDataRow, summaryRow);
  }
  SpreadsheetApp.flush();
  SpreadsheetApp.getUi().alert(`อัปเดตสูตร SUM เรียบร้อย (แถว 10 ถึง ${lastDataRow}, แถวสรุป ${summaryRow})`);
}

function updateSummaryRowFormulas_(sheet, lastDataRow, summaryRow) {
  for (let c = CONFIG.FEE_START_COL; c <= CONFIG.SUM_COL; c++) {
    const colLetter = columnToLetter_(c);
    sheet.getRange(summaryRow, c).setFormula(`=SUM(${colLetter}${CONFIG.DATA_START_ROW}:${colLetter}${lastDataRow})`);
  }
}

function findMemberRow_(sheet, lastDataRow, memberId) {
  if (lastDataRow < CONFIG.DATA_START_ROW) return -1;
  const target = String(memberId).trim();
  const ids = sheet.getRange(CONFIG.DATA_START_ROW, 1, lastDataRow - CONFIG.DATA_START_ROW + 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0] || '').trim() === target) {
      return CONFIG.DATA_START_ROW + i;
    }
  }
  return -1;
}

function resolveTargetColumn_(type, index) {
  if (type === 'fee') {
    if (index < 1 || index > CONFIG.FEE_COUNT) throw new Error('ลำดับค่าธรรมเนียมไม่ถูกต้อง (1-7)');
    return CONFIG.FEE_START_COL + index - 1;
  }
  if (type === 'round') {
    if (index < 1 || index > CONFIG.ROUND_COUNT) throw new Error('ลำดับครั้งไม่ถูกต้อง (1-10)');
    return CONFIG.ROUND_START_COL + index - 1;
  }
  throw new Error('ประเภทคอลัมน์ต้องเป็น round หรือ fee');
}

function columnToLetter_(col) {
  let letter = '';
  let temp = col;
  while (temp > 0) {
    const mod = (temp - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    temp = Math.floor((temp - mod) / 26);
  }
  return letter;
}

/**
 * บันทึกประวัติการทำรายการลงชีท Log_การจัดเก็บ
 */
function appendAuditLog_(ss, entry) {
  let logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!logSheet) {
    logSheet = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
    logSheet.appendRow(['วันเวลา', 'ผู้บันทึก', 'รายการ', 'เลขที่สมาชิก', 'รายนาม', 'หมวด/ครั้งที่', 'จำนวนเงิน (บาท)', 'หมายเหตุ']);
    logSheet.getRange(1, 1, 1, 8).setFontWeight('bold');
  }
  let userEmail = '-';
  try {
    userEmail = Session.getActiveUser().getEmail() || '-';
  } catch (e) {}

  logSheet.appendRow([
    Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss'),
    userEmail,
    entry.action,
    entry.memberId,
    entry.memberName,
    entry.item,
    entry.amount,
    entry.note || ''
  ]);
}

function getRecentLogs_(ss, limit) {
  const logSheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!logSheet || logSheet.getLastRow() <= 1) return [];
  const lastRow = logSheet.getLastRow();
  const count = Math.min(limit || 25, lastRow - 1);
  const startRow = lastRow - count + 1;
  const rows = logSheet.getRange(startRow, 1, count, 8).getDisplayValues();
  return rows.reverse().map(r => ({
    time: r[0],
    user: r[1],
    action: r[2],
    memberId: r[3],
    memberName: r[4],
    item: r[5],
    amount: Number(String(r[6] || '0').replace(/,/g, '')) || 0,
    note: r[7]
  }));
}

/**
 * ดึงรายชื่อไฟล์ในโฟลเดอร์ Google Drive กพม.พล.
 */
function listDriveFiles_() {
  try {
    const folder = DriveApp.getFolderById(CONFIG.FOLDER_ID);
    const files = folder.getFiles();
    const out = [];
    while (files.hasNext()) {
      const f = files.next();
      out.push({
        name: f.getName(),
        url: f.getUrl(),
        mimeType: f.getMimeType(),
        updated: Utilities.formatDate(f.getLastUpdated(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm')
      });
    }
    out.sort((a, b) => a.name.localeCompare(b.name, 'th'));
    return out;
  } catch (e) {
    return [];
  }
}

/**
 * ดึงรูปภาพ QR Code พร้อมเพย์จาก Google Drive เป็น Data URI เพื่อแสดงในหน้าเว็บโดยตรง
 */
function getQrDataUri_() {
  try {
    const file = DriveApp.getFileById(CONFIG.QR_FILE_ID);
    const blob = file.getBlob();
    const mime = blob.getContentType() || 'image/jpeg';
    const b64 = Utilities.base64Encode(blob.getBytes());
    return `data:${mime};base64,${b64}`;
  } catch (e) {
    return '';
  }
}

/**
 * สร้างหรือคืนค่าชีททะเบียนใบสำคัญรับเงิน
 */
function ensureReceiptSheet_(ss) {
  let rSheet = ss.getSheetByName(CONFIG.RECEIPT_SHEET_NAME);
  if (!rSheet) {
    rSheet = ss.insertSheet(CONFIG.RECEIPT_SHEET_NAME);
    rSheet.appendRow([
      'เลขที่ใบสำคัญรับเงิน', 'วันที่ชำระ', 'เลขที่สมาชิก', 'รายนาม/ฉายา',
      'วัด', 'ตำบล', 'รายการที่ชำระ', 'จำนวนเงิน (บาท)',
      'ช่องทางชำระ', 'ผู้รับเงิน', 'หมายเหตุ', 'ลิงก์หลักฐาน', 'เวลาบันทึก'
    ]);
    rSheet.getRange(1, 1, 1, 13).setFontWeight('bold');
  }
  return rSheet;
}

function generateNextReceiptNo_(ss) {
  const year2 = String((new Date().getFullYear() + 543) % 100);
  const rSheet = ss.getSheetByName(CONFIG.RECEIPT_SHEET_NAME);
  const nextNum = rSheet && rSheet.getLastRow() > 1 ? rSheet.getLastRow() : 1;
  return `กพม-วบ-${year2}/${String(nextNum).padStart(3, '0')}`;
}

function appendReceiptRow_(ss, rec) {
  const rSheet = ensureReceiptSheet_(ss);
  const recordedAt = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  rSheet.appendRow([
    rec.receiptNo,
    rec.paymentDate,
    rec.memberId,
    rec.memberName,
    rec.wat,
    rec.tambon,
    rec.itemLabel,
    rec.amount,
    rec.paymentMethod,
    rec.receiver,
    rec.note || '',
    rec.slipUrl || '',
    recordedAt
  ]);
  return Object.assign({}, rec, { recordedAt });
}

function getReceipts_(ss, limit) {
  const rSheet = ss.getSheetByName(CONFIG.RECEIPT_SHEET_NAME);
  if (!rSheet || rSheet.getLastRow() <= 1) return [];
  const lastRow = rSheet.getLastRow();
  const count = Math.min(limit || 100, lastRow - 1);
  const startRow = lastRow - count + 1;
  const rows = rSheet.getRange(startRow, 1, count, 13).getDisplayValues();
  return rows.reverse().map(r => ({
    receiptNo: r[0],
    paymentDate: r[1],
    memberId: r[2],
    memberName: r[3],
    wat: r[4],
    tambon: r[5],
    itemLabel: r[6],
    amount: Number(String(r[7] || '0').replace(/,/g, '')) || 0,
    paymentMethod: r[8],
    receiver: r[9],
    note: r[10],
    slipUrl: r[11],
    recordedAt: r[12]
  }));
}

function saveSlipToDriveIfPresent_(payload, refCode, subFolderName, itemId) {
  if (!payload || !payload.slipBase64) return '';
  try {
    const root = DriveApp.getFolderById(CONFIG.FOLDER_ID);
    const subName = subFolderName || 'หลักฐาน_ใบสำคัญรับเงิน';
    const folders = root.getFoldersByName(subName);
    const targetFolder = folders.hasNext() ? folders.next() : root.createFolder(subName);
    const bytes = Utilities.base64Decode(payload.slipBase64);
    const safeNo = String(refCode || 'receipt').replace(/[^\w\u0E00-\u0E7F-]/g, '_');
    const idPart = itemId !== undefined && itemId !== null ? itemId : (payload.memberId || 'item');
    const fileName = `${safeNo}_${idPart}_${payload.slipName || 'slip.jpg'}`;
    const blob = Utilities.newBlob(bytes, payload.slipMime || 'image/jpeg', fileName);
    const file = targetFolder.createFile(blob);
    return file.getUrl();
  } catch (e) {
    return '';
  }
}

/* ============================================================
 * นิตยภัต พระสังฆาธิการ พระสมณศักดิ์และพระเปรียญ ประจำปีงบประมาณ 2570 (แบบ นภ.3 อำเภอวัดโบสถ์)
 * ชีท "นิตยภัต-2570": แถว 1-4 ส่วนหัว · แถว 6 หัวตาราง · แถว 7 เป็นต้นไปข้อมูล · แถวถัดจากข้อมูลสุดท้ายคือแถวรวม
 * คอลัมน์: A ลำดับที่ | B ชื่อ - ฉายา | C วัด | D ตำบล | E ตำแหน่ง | F เดือนละ | G รวม (=F*I) | H หมายเหตุ | I จำนวนเดือน | J กลุ่ม
 * ============================================================ */

const NP = {
  HEADER_ROW: 6,
  DATA_START_ROW: 7,
  COLS: 10, // A..J
  PERIOD_MONTHS: 6, // ตุลาคม 2569 - มีนาคม 2570
  PERIODS: [
    { key: '2569-10', label: 'ตุลาคม 2569' },
    { key: '2569-11', label: 'พฤศจิกายน 2569' },
    { key: '2569-12', label: 'ธันวาคม 2569' },
    { key: '2570-01', label: 'มกราคม 2570' },
    { key: '2570-02', label: 'กุมภาพันธ์ 2570' },
    { key: '2570-03', label: 'มีนาคม 2570' }
  ],
  FISCAL_YEAR: 2570,
  PERIOD_TEXT: 'เดือนตุลาคม 2569 - เดือนมีนาคม 2570',
  FORM_CODE: 'นภ.3',
  TITLE: 'บัญชีรายละเอียดเงินอุดหนุนอุปถัมภ์นิตยภัต พระสังฆาธิการ พระสมณศักดิ์และพระเปรียญ',
  SIGNATORY: 'พระครูสังวรยติวัฒน์',
  SIGNATORY_TITLE: 'เจ้าคณะอำเภอวัดโบสถ์',
  TOTAL_LABEL: 'รวมเป็นเงินทั้งสิ้น',
  HEADERS: ['ลำดับที่', 'ชื่อ - ฉายา', 'วัด', 'ตำบล', 'ตำแหน่ง', 'เดือนละ', 'รวม 6 เดือน', 'หมายเหตุ', 'จำนวนเดือน', 'กลุ่ม'],
  PAYMENT_HEADERS: [
    'ลำดับที่บัญชี', 'รหัสเดือน', 'เดือน', 'ชื่อ - ฉายา', 'วัด', 'ตำบล',
    'ยอดที่รับ (บาท)', 'วันที่รับ', 'ช่องทางชำระ', 'ผู้รับเงิน',
    'หมายเหตุ', 'ลิงก์หลักฐาน', 'เวลาบันทึก'
  ],
  PAYMENT_COL_WIDTHS: [90, 90, 130, 240, 160, 110, 120, 120, 170, 200, 200, 240, 160]
};

const NP_GROUPS = [
  { label: 'จอ./รจอ./เลข.จอ./จต./เลข.จต.', heading: 'อำเภอ วัดโบสถ์(จอ.,รจอ.,เลข.จอ.,จต. และ เลข.จต.)' },
  { label: 'ทั่วไป', heading: 'อำเภอ วัดโบสถ์(ทั่วไป)' },
  { label: 'เจ้าอาวาส', heading: 'อำเภอ วัดโบสถ์(เจ้าอาวาส)' }
];
const [NP_G_COMMITTEE, NP_G_GENERAL, NP_G_ABBOT] = NP_GROUPS.map(g => g.label);

// ข้อมูลตั้งต้นจากแบบ นภ.3 "วัดโบสถ์ บัญชีนิตยภัต ปี 2570" (46 รายการ · เดือนละ 95,700 · รวม 574,200 บาท)
// [ชื่อ - ฉายา, วัด, ตำบล, ตำแหน่ง, เดือนละ, หมายเหตุ, กลุ่ม]
const NP_SEED_2570 = [
  ['พระครูสังวรยติวัฒน์', 'บ้านเนินมะครึด', 'วัดโบสถ์', 'จอ. วัดโบสถ์', 3100, 'เจ้าอาวาส', NP_G_COMMITTEE],
  ['พระครูศรีธรรมสาร', 'กุญชรทรงธรรม', 'วัดโบสถ์', 'รจอ. วัดโบสถ์', 3800, 'เจ้าอาวาส/ปธ.6/ทจอ.ชพ.', NP_G_COMMITTEE],
  ['พระอธิการปัญญาบุญฤทธิ์ สุรปญฺโญ', 'เหล่าขวัญ', 'ท้อแท้', 'เลข.รจอ. วัดโบสถ์', 1800, 'เจ้าอาวาส', NP_G_COMMITTEE],
  ['พระครูโอภาสสุภกิจ', 'คุ้งใหญ่', 'ท้อแท้', 'จต. ท้อแท้', 2700, 'จต.ชท. /เจ้าอาวาส/ปธ.6/เดิม เจ้าอธิการมีศักดิ์จิรสุโภ', NP_G_COMMITTEE],
  ['พระปิยณัฐ ฐิตธมฺโม', 'ช่างเหล็ก', 'วัดโบสถ์', 'เลข.จต. ท้อแท้', 1200, '', NP_G_COMMITTEE],
  ['พระสมุห์สุรสิงห์ ปภสฺสโร', 'หนองขอน', 'วัดโบสถ์', 'จต. คันโช้ง เขต 1', 2500, '', NP_G_COMMITTEE],
  ['พระอธิการวัฒนา สิริวฑฺฒโน', 'ท่าแก่ง', 'บ้านยาง', 'เลข.จต. คันโช้ง เขต 1', 1800, 'เจ้าอาวาส', NP_G_COMMITTEE],
  ['พระครูสมุห์ อโณทัยร์สุเมธโส', 'ศรีปทุมทอง', 'คันโช้ง', 'จต. คันโช้ง เขต 2', 2500, 'เจ้าอวาส', NP_G_COMMITTEE],
  ['พระจักรี กตสาโร', 'ศรีปทุมทอง', 'คันโช้ง', 'เลข.จต. คันโช้ง เขต 2', 1200, '', NP_G_COMMITTEE],
  ['เจ้าอธิการชลปราการ ขนฺติจิตฺโต', 'บัวหลวง', 'วัดโบสถ์', 'จต. ท่างาม', 2500, 'เจ้าอาวาส', NP_G_COMMITTEE],
  ['พระวัชรินทร์ เตชปญฺโญ', 'โบสถ์', 'วัดโบสถ์', 'เลข.จต. ท่างาม', 1200, '', NP_G_COMMITTEE],
  ['พระสมุห์ฐาปกรณ์ เขมจิตฺโต', 'กุญชรทรงธรรม', 'วัดโบสถ์', 'จต. วัดโบสถ์', 2500, 'เลข.จอ.วัดโบสถ์', NP_G_COMMITTEE],
  ['พระสัญญา สุภาทาโร', 'บ้านเนินมะครึด', 'วัดโบสถ์', 'เลข.จต. วัดโบสถ์', 1200, '', NP_G_COMMITTEE],
  ['เจ้าอธิการไพโรจน์ เขมกาโร', 'นาขาม', 'บ้านยาง', 'จต. บ้านยาง', 2500, 'เจ้าอาวาส', NP_G_COMMITTEE],
  ['พระปลัด ชาญชัย อตฺตทีโป', 'โบสถ์', 'วัดโบสถ์', 'จต. หินลาด', 2500, 'เจ้าอาวาส', NP_G_COMMITTEE],
  ['พระเอกวิวัฒน์ ปิยธมฺโม', 'โบสถ์', 'วัดโบสถ์', 'เลข.จต. หินลาด', 1200, '', NP_G_COMMITTEE],
  ['พระครูวิทิตตันติคุณ', 'น้ำคบ', 'บ้านยาง', 'จร.ชอ.', 2700, '', NP_G_GENERAL],
  ['พระครูอุดมกาญจนกิจ', 'ทองแท้', 'ท้อแท้', 'จร.ชท.', 2500, '', NP_G_GENERAL],
  ['พระครูวิจิตรศีลวัฒน์', 'แก่งคันนา', 'คันโช้ง', 'จร.ชท', 2500, 'เดิม พระอธิการแผน ภูริสีโล', NP_G_GENERAL],
  ['พระครูสุนทรพัฒนพิธาน', 'หินลาด', 'หินลาด', 'ที่ปรึกษา จต. คันโช้ง เขต 2', 3400, 'ทจอ.ชอ./เจ้าอาวาส', NP_G_GENERAL],
  ['พระครูสุวิมลชัยคุณ', 'ช่างเหล็ก', 'วัดโบสถ์', 'ที่ปรึกษา จอ. วัดโบสถ์', 3400, 'จอ.ชอ. /เจ้าอาวาส', NP_G_GENERAL],
  ['พระครูถาวรคามเขต', 'บ้านน้อย', 'หินลาด', 'ที่ปรึกษา จต. หินลาด', 3100, 'จต.ชอ./เจ้าอาวาส', NP_G_GENERAL],
  ['พระมหาฤทธิชัย กลฺยาโณ', 'ยางวนาราม', 'ท่างาม', 'เจ้าอาวาส กิตติมศักดิ์', 1800, '', NP_G_GENERAL],
  ['เจ้าอธิการดิเรก ธีรธมฺโม', 'เสนาสน์', 'ท่างาม', 'จต. ท่างาม กิตติมศักดิ์', 2500, 'เจ้าอาวาส', NP_G_GENERAL],
  ['พระอธิการอดุลย์ จนฺทาโภ', 'ดงสังโฆ', 'คันโช้ง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการอภิชาติ อภิชาโต', 'น้ำโจน', 'คันโช้ง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการหนาม วิชฺชาธโร', 'สุวรรณเนินปากพาน', 'คันโช้ง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการสมบัติ ปิยสีโล', 'หนองลวก', 'คันโช้ง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการดำเนิน กิตฺติคุโณ', 'หนองบอน', 'คันโช้ง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการนิพันธ์ ธมฺมทีโป', 'ห้วงเจียง', 'คันโช้ง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการจรณ จิตฺตสํวโร', 'นอก', 'ท้อแท้', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการสัมพันธ์ อตฺตทีโป', 'เขาไร่ศรีราชา', 'ท่างาม', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการประเชิญ อุตฺตโม', 'ยางวนาราม', 'ท่างาม', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการมานิจ มหาวิริโย', 'น้ำหักพัฒนา', 'บ้านยาง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการมานพ สนฺธิฐฺเฉโต', 'ป่าแก้วมณี', 'บ้านยาง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการพาทิศ อภิปุณฺโณ', 'คลองช้าง', 'วัดโบสถ์', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการวิสิษฐ์ ถิรปุญฺโณ', 'ท่าเข้', 'หินลาด', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการเจริญ อินฺทงฺกโร', 'บ้านชาน', 'หินลาด', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการพีระพันธ์ วิสุทฺธสทฺโธ', 'ท่าหนอง', 'หินลาด', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการสุพล พลวฑฺฒโน', 'บ้านโนน', 'หินลาด', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการไสว สุทธิสทฺโธ', 'ตะเคียนเตี้ย', 'คันโช้ง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการสนอง ปิยธมฺโม', 'คันโช้งวนาราม', 'คันโช้ง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการบุญมี กนฺตสีโล', 'ป่าคายวิสุทธาราม', 'บ้านยาง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการเรือง ปภาธโร', 'ท่างาม', 'วัดโบสถ์', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการวัชระพล ฉนฺทกาโม', 'ดงกระบาก', 'ท้อแท้', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT],
  ['พระอธิการกิตติพงษ์ สุขิโต', 'ท่าสะเดาะศรัทธาราม', 'บ้านยาง', 'เจ้าอาวาส', 1800, '', NP_G_ABBOT]
];

function getNiyaphatSheet_(ss) {
  return ss.getSheetByName(CONFIG.NIYAPHAT_SHEET_NAME);
}

/**
 * คืนชีทนิตยภัต (สร้างใหม่จากข้อมูล นภ.3 เมื่อยังไม่มีชีท)
 */
function ensureNiyaphatSheet_(ss) {
  let sheet = getNiyaphatSheet_(ss);
  if (sheet) return sheet;
  sheet = ss.insertSheet(CONFIG.NIYAPHAT_SHEET_NAME);
  writeNiyaphatSheet_(sheet);
  return sheet;
}

/**
 * เขียนชีทนิตยภัตทั้งหมดจากข้อมูลตั้งต้น นภ.3 (ล้างข้อมูลเดิมทั้งชีท)
 */
function writeNiyaphatSheet_(sheet) {
  sheet.clear();
  sheet.setFrozenRows(NP.HEADER_ROW);
  sheet.getRange('A1').setValue('จังหวัด');
  sheet.getRange('B1').setValue('พิษณุโลก');
  sheet.getRange('D1').setValue('นิกาย');
  sheet.getRange('E1').setValue('มหานิกาย');
  sheet.getRange('J1').setValue(NP.FORM_CODE);
  sheet.getRange('A2').setValue(NP.TITLE);
  sheet.getRange('A3').setValue(`ประจำปีงบประมาณ ${NP.FISCAL_YEAR} ${NP.PERIOD_TEXT}`);
  sheet.getRange('A4').setValue('ข้อมูล ณ');
  sheet.getRange('B4').setValue(formatThaiDate_(new Date()));
  sheet.getRange('A2:A3').setFontWeight('bold');
  sheet.getRange(NP.HEADER_ROW, 1, 1, NP.COLS).setValues([NP.HEADERS]);
  sheet.getRange(NP.HEADER_ROW, 1, 1, NP.COLS).setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');

  const widths = [60, 280, 160, 90, 200, 80, 90, 280, 80, 170];
  widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));

  const n = NP_SEED_2570.length;
  const rows = NP_SEED_2570.map((r, i) => [i + 1, r[0], r[1], r[2], r[3], r[4], '', r[5], NP.PERIOD_MONTHS, r[6]]);
  sheet.getRange(NP.DATA_START_ROW, 1, n, NP.COLS).setValues(rows);
  formatNiyaphatDataRows_(sheet, NP.DATA_START_ROW, NP.DATA_START_ROW + n - 1);
  writeNiyaphatTotalRow_(sheet, NP.DATA_START_ROW + n - 1);
}

/**
 * จัดรูปแบบ + สูตรคอลัมน์ G (= เดือนละ × จำนวนเดือน) ของแถวข้อมูล rowFrom..rowTo
 */
function formatNiyaphatDataRows_(sheet, rowFrom, rowTo) {
  const n = rowTo - rowFrom + 1;
  if (n <= 0) return;
  const formulas = [];
  for (let r = rowFrom; r <= rowTo; r++) formulas.push([`=F${r}*I${r}`]);
  sheet.getRange(rowFrom, 7, n, 1).setFormulas(formulas);
  sheet.getRange(rowFrom, 6, n, 2).setNumberFormat('#,##0');
  sheet.getRange(rowFrom, 9, n, 1).setNumberFormat('0');
  sheet.getRange(rowFrom, 1, n, NP.COLS).setWrap(true).setVerticalAlignment('top');
}

function writeNiyaphatTotalRow_(sheet, lastDataRow) {
  const totalRow = lastDataRow + 1;
  const hasData = lastDataRow >= NP.DATA_START_ROW;
  sheet.getRange(totalRow, 1, 1, NP.COLS).clearContent().setFontWeight('bold');
  sheet.getRange(totalRow, 5).setValue(NP.TOTAL_LABEL);
  if (hasData) {
    sheet.getRange(totalRow, 6).setFormula(`=SUM(F${NP.DATA_START_ROW}:F${lastDataRow})`);
    sheet.getRange(totalRow, 7).setFormula(`=SUM(G${NP.DATA_START_ROW}:G${lastDataRow})`);
  } else {
    sheet.getRange(totalRow, 6, 1, 2).setValues([[0, 0]]);
  }
  sheet.getRange(totalRow, 8).setValue('บาท');
  sheet.getRange(totalRow, 6, 1, 2).setNumberFormat('#,##0');
}

/**
 * หาแถวข้อมูลสุดท้าย (ลำดับที่เป็นตัวเลข) และแถวรวม (ถัดจากข้อมูลสุดท้าย 1 แถว)
 */
function findNiyaphatBounds_(sheet) {
  let lastDataRow = NP.DATA_START_ROW - 1;
  const lastRow = sheet.getLastRow();
  if (lastRow >= NP.DATA_START_ROW) {
    const colA = sheet.getRange(NP.DATA_START_ROW, 1, lastRow - NP.DATA_START_ROW + 1, 1).getDisplayValues();
    for (let i = 0; i < colA.length; i++) {
      if (/^\d+$/.test(String(colA[i][0] || '').trim())) lastDataRow = NP.DATA_START_ROW + i;
    }
  }
  return { lastDataRow, totalRow: lastDataRow + 1 };
}

function findNiyaphatRowBySeq_(sheet, lastDataRow, seq) {
  if (lastDataRow < NP.DATA_START_ROW) return -1;
  const target = Number(seq);
  const ids = sheet.getRange(NP.DATA_START_ROW, 1, lastDataRow - NP.DATA_START_ROW + 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (Number(String(ids[i][0] || '').trim()) === target) return NP.DATA_START_ROW + i;
  }
  return -1;
}

function buildNpPaymentHeaderMap_(headers) {
  const map = {};
  headers.forEach((h, i) => {
    const key = String(h || '').trim();
    if (key) map[key] = i;
  });
  return map;
}

function buildTambonBySeqMap_(ss) {
  const map = {};
  NP_SEED_2570.forEach((r, idx) => { map[idx + 1] = r[2]; });
  const roster = getNiyaphatSheet_(ss);
  if (roster) {
    const { lastDataRow } = findNiyaphatBounds_(roster);
    if (lastDataRow >= NP.DATA_START_ROW) {
      const disp = roster.getRange(NP.DATA_START_ROW, 1, lastDataRow - NP.DATA_START_ROW + 1, 4).getDisplayValues();
      disp.forEach(r => {
        const seq = Number(String(r[0] || '').trim());
        const tambon = String(r[3] || '').trim();
        if (Number.isInteger(seq) && tambon) map[seq] = tambon;
      });
    }
  }
  return map;
}

function formatNiyaphatPaymentSheet_(sheet) {
  const totalCols = NP.PAYMENT_HEADERS.length;
  sheet.getRange(1, 1, 1, totalCols).setFontWeight('bold').setWrap(true);
  sheet.setFrozenRows(1);
  NP.PAYMENT_COL_WIDTHS.forEach((w, i) => sheet.setColumnWidth(i + 1, w));
}

function ensureNiyaphatPaymentSheet_(ss) {
  let sheet = ss.getSheetByName(CONFIG.NIYAPHAT_PAYMENT_SHEET_NAME);
  const totalCols = NP.PAYMENT_HEADERS.length;
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.NIYAPHAT_PAYMENT_SHEET_NAME);
    sheet.appendRow(NP.PAYMENT_HEADERS);
    formatNiyaphatPaymentSheet_(sheet);
    return sheet;
  }

  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(h => String(h || '').trim());
  const missingCol = NP.PAYMENT_HEADERS.some(h => !headers.includes(h));
  if (!missingCol) return sheet;

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const curLastCol = Math.max(sheet.getLastColumn(), 1);
    const curHeaders = sheet.getRange(1, 1, 1, curLastCol).getDisplayValues()[0].map(h => String(h || '').trim());
    if (!NP.PAYMENT_HEADERS.some(h => !curHeaders.includes(h))) return sheet;

    const oldMap = buildNpPaymentHeaderMap_(curHeaders);
    const lastRow = sheet.getLastRow();
    const migratedRows = [];
    if (lastRow > 1) {
      const tambonBySeq = buildTambonBySeqMap_(ss);
      const rawVals = sheet.getRange(2, 1, lastRow - 1, curLastCol).getValues();
      const dispVals = sheet.getRange(2, 1, lastRow - 1, curLastCol).getDisplayValues();
      const pickRaw = (i, key, fallback) => oldMap[key] !== undefined ? rawVals[i][oldMap[key]] : fallback;
      const pickDisp = (i, key, fallback) => oldMap[key] !== undefined ? dispVals[i][oldMap[key]] : fallback;

      for (let i = 0; i < rawVals.length; i++) {
        const seqVal = pickRaw(i, 'ลำดับที่บัญชี', '');
        const seqNum = Number(String(pickDisp(i, 'ลำดับที่บัญชี', '')).trim());
        const tambon = String(pickDisp(i, 'ตำบล', '')).trim() || tambonBySeq[seqNum] || '';
        migratedRows.push([
          seqVal,
          String(pickDisp(i, 'รหัสเดือน', '')).trim(),
          String(pickDisp(i, 'เดือน', '')).trim(),
          pickRaw(i, 'ชื่อ - ฉายา', ''),
          pickRaw(i, 'วัด', ''),
          tambon,
          pickRaw(i, 'ยอดที่รับ (บาท)', ''),
          pickRaw(i, 'วันที่รับ', ''),
          String(pickDisp(i, 'ช่องทางชำระ', '')).trim(),
          String(pickDisp(i, 'ผู้รับเงิน', '')).trim(),
          pickRaw(i, 'หมายเหตุ', ''),
          String(pickDisp(i, 'ลิงก์หลักฐาน', '')).trim(),
          pickRaw(i, 'เวลาบันทึก', '')
        ]);
      }
    }

    sheet.getRange(1, 1, 1, totalCols).setValues([NP.PAYMENT_HEADERS]);
    if (migratedRows.length) {
      const colMap = buildNpPaymentHeaderMap_(NP.PAYMENT_HEADERS);
      sheet.getRange(2, colMap['รหัสเดือน'] + 1, migratedRows.length, 2).setNumberFormat('@');
      sheet.getRange(2, 1, migratedRows.length, totalCols).setValues(migratedRows);
      sheet.getRange(2, colMap['ลำดับที่บัญชี'] + 1, migratedRows.length, 1).setNumberFormat('0');
      sheet.getRange(2, colMap['ยอดที่รับ (บาท)'] + 1, migratedRows.length, 1).setNumberFormat('#,##0');
    }
    formatNiyaphatPaymentSheet_(sheet);
    SpreadsheetApp.flush();
    return sheet;
  } finally {
    lock.releaseLock();
  }
}

/**
 * อ่านชีทนิตยภัตทั้งหมดสำหรับแดชบอร์ด (สร้างชีทให้อัตโนมัติถ้ายังไม่มี)
 */
function getNiyaphatData_(ss) {
  const base = {
    sheetName: CONFIG.NIYAPHAT_SHEET_NAME,
    formCode: NP.FORM_CODE,
    title: NP.TITLE,
    fiscalYear: NP.FISCAL_YEAR,
    periodText: NP.PERIOD_TEXT,
    periodMonths: NP.PERIOD_MONTHS,
    months: NP.PERIODS.map(p => ({ key: p.key, label: p.label })),
    signatory: NP.SIGNATORY,
    signatoryTitle: NP.SIGNATORY_TITLE,
    asOfText: '',
    groups: NP_GROUPS.map(g => ({ label: g.label, heading: g.heading })),
    rows: [],
    totals: { count: 0, monthly: 0, grand: 0, byGroup: {}, paymentsByMonth: {} },
    missing: false,
    error: ''
  };

  let sheet;
  try {
    sheet = ensureNiyaphatSheet_(ss);
  } catch (e) {
    return Object.assign(base, { missing: true, error: e.message });
  }

  const paymentSheet = ensureNiyaphatPaymentSheet_(ss);
  const paymentBySeq = {};
  const paymentsByMonth = {};
  NP.PERIODS.forEach(p => { paymentsByMonth[p.key] = { count: 0, total: 0 }; });
  if (paymentSheet.getLastRow() > 1) {
    const pColCount = Math.max(paymentSheet.getLastColumn(), NP.PAYMENT_HEADERS.length);
    const pHeaders = paymentSheet.getRange(1, 1, 1, pColCount).getDisplayValues()[0];
    const pMap = buildNpPaymentHeaderMap_(pHeaders);
    const colVal = (rec, key) => pMap[key] !== undefined ? String(rec[pMap[key]] || '').trim() : '';
    const records = paymentSheet.getRange(2, 1, paymentSheet.getLastRow() - 1, pColCount).getDisplayValues();
    records.forEach(record => {
      const seq = Number(colVal(record, 'ลำดับที่บัญชี'));
      const monthKey = colVal(record, 'รหัสเดือน');
      const month = NP.PERIODS.find(p => p.key === monthKey);
      const amount = Number(colVal(record, 'ยอดที่รับ (บาท)').replace(/,/g, ''));
      if (!Number.isInteger(seq) || !month || !Number.isFinite(amount) || amount <= 0) return;
      if (!paymentBySeq[seq]) paymentBySeq[seq] = {};
      paymentBySeq[seq][monthKey] = {
        tambon: colVal(record, 'ตำบล'),
        amount,
        paidDate: colVal(record, 'วันที่รับ'),
        paymentMethod: colVal(record, 'ช่องทางชำระ'),
        receiver: colVal(record, 'ผู้รับเงิน'),
        note: colVal(record, 'หมายเหตุ'),
        slipUrl: colVal(record, 'ลิงก์หลักฐาน')
      };
      paymentsByMonth[monthKey].count++;
      paymentsByMonth[monthKey].total += amount;
    });
  }

  const rows = [];
  const { lastDataRow } = findNiyaphatBounds_(sheet);
  if (lastDataRow >= NP.DATA_START_ROW) {
    const n = lastDataRow - NP.DATA_START_ROW + 1;
    const disp = sheet.getRange(NP.DATA_START_ROW, 1, n, NP.COLS).getDisplayValues();
    for (let i = 0; i < n; i++) {
      const d = disp[i];
      const monthly = Number(String(d[5] || '').replace(/,/g, ''));
      const monthsRaw = String(d[8] || '').trim();
      const months = monthsRaw === '' ? NP.PERIOD_MONTHS : Number(monthsRaw);
      rows.push({
        seq: Number(String(d[0]).trim()),
        rowNum: NP.DATA_START_ROW + i,
        name: String(d[1] || '').trim(),
        wat: String(d[2] || '').trim(),
        tambon: String(d[3] || '').trim(),
        position: String(d[4] || '').trim(),
        monthly: isNaN(monthly) ? 0 : monthly,
        months: isNaN(months) ? 0 : months,
        total: (isNaN(monthly) ? 0 : monthly) * (isNaN(months) ? 0 : months),
        note: String(d[7] || '').trim(),
        group: String(d[9] || '').trim(),
        payments: paymentBySeq[Number(String(d[0]).trim())] || {}
      });
    }
  }

  const totals = { count: rows.length, monthly: 0, grand: 0, byGroup: {}, paymentsByMonth };
  rows.forEach(r => {
    if (!totals.byGroup[r.group]) totals.byGroup[r.group] = { count: 0, monthly: 0, grand: 0 };
    totals.byGroup[r.group].count++;
    totals.byGroup[r.group].monthly += r.monthly;
    totals.byGroup[r.group].grand += r.total;
    totals.monthly += r.monthly;
    totals.grand += r.total;
  });

  return Object.assign(base, {
    asOfText: String(sheet.getRange('B4').getDisplayValue() || '').trim(),
    rows,
    totals
  });
}

/**
 * ตรวจและทำค่าที่รับจากฟอร์มให้เป็นมาตรฐานก่อนเขียนลงชีท
 */
function npNormalizePayload_(payload) {
  if (!payload) throw new Error('ไม่พบข้อมูลที่ส่งมา');
  const name = String(payload.name || '').trim();
  if (!name) throw new Error('กรุณาระบุชื่อ - ฉายา');
  const wat = String(payload.wat || '').trim();
  const tambon = String(payload.tambon || '').trim();
  const position = String(payload.position || '').trim();
  const note = String(payload.note || '').trim();
  const monthly = Number(payload.monthly);
  if (payload.monthly === '' || payload.monthly === null || payload.monthly === undefined || isNaN(monthly) || monthly < 0) {
    throw new Error('เดือนละ ต้องเป็นตัวเลขตั้งแต่ 0 ขึ้นไป');
  }
  const hasMonths = payload.months !== '' && payload.months !== null && payload.months !== undefined;
  const months = hasMonths ? Number(payload.months) : NP.PERIOD_MONTHS;
  if (isNaN(months) || months < 0 || months > 12 || Math.floor(months) !== months) {
    throw new Error('จำนวนเดือน ต้องเป็นจำนวนเต็ม 0-12');
  }
  const group = String(payload.group || '').trim();
  if (!group) throw new Error('กรุณาเลือกกลุ่ม');
  return { name, wat, tambon, position, note, monthly, months, group, total: monthly * months };
}

function npWriteRow_(sheet, rowNum, seq, f) {
  sheet.getRange(rowNum, 1, 1, NP.COLS).setValues([[seq, f.name, f.wat, f.tambon, f.position, f.monthly, '', f.note, f.months, f.group]]);
  formatNiyaphatDataRows_(sheet, rowNum, rowNum);
}

function npAfterWrite_(ss, sheet, entry) {
  sheet.getRange('B4').setValue(formatThaiDate_(new Date()));
  appendAuditLog_(ss, entry);
  SpreadsheetApp.flush();
}

/**
 * สร้างชีทนิตยภัต 2570 จาก นภ.3 (เรียกจากเว็บเมื่อสร้างอัตโนมัติไม่สำเร็จ)
 */
function createNiyaphatSheet() {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    ensureNiyaphatSheet_(getSpreadsheet_());
    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

/**
 * เมนู: สร้างชีทนิตยภัต 2570 หรือรีเซ็ตจากข้อมูล นภ.3 (ยืนยันก่อนเมื่อชีทมีอยู่แล้ว)
 */
function setupNiyaphatSheetMenu() {
  const ui = SpreadsheetApp.getUi();
  const ss = getSpreadsheet_();
  const existing = getNiyaphatSheet_(ss);
  if (existing) {
    const res = ui.alert(
      `รีเซ็ตชีท ${CONFIG.NIYAPHAT_SHEET_NAME}?`,
      `ชีทนี้มีอยู่แล้ว การรีเซ็ตจะล้างข้อมูลที่แก้ไขไว้ทั้งหมด แล้วสร้างใหม่จากแบบ ${NP.FORM_CODE} (${NP_SEED_2570.length} รายการ)`,
      ui.ButtonSet.YES_NO
    );
    if (res !== ui.Button.YES) return;
    const paymentSheet = ss.getSheetByName(CONFIG.NIYAPHAT_PAYMENT_SHEET_NAME);
    if (paymentSheet && paymentSheet.getLastRow() > 1) {
      ui.alert('รีเซ็ตไม่ได้ เนื่องจากมีประวัติรับนิตยภัตในชีทบันทึกจ่ายแล้ว');
      return;
    }
    writeNiyaphatSheet_(existing);
  } else {
    ensureNiyaphatSheet_(ss);
  }
  SpreadsheetApp.flush();
  ui.alert(`ชีท ${CONFIG.NIYAPHAT_SHEET_NAME} พร้อมใช้งานแล้ว`);
}

/**
 * แก้ไขรายการนิตยภัตตามลำดับที่
 * @param {Object} payload { seq, name, wat, tambon, position, monthly, months, note, group }
 */
function updateNiyaphatRow(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const sheet = ensureNiyaphatSheet_(ss);
    const { lastDataRow } = findNiyaphatBounds_(sheet);
    const seq = Number(payload && payload.seq);
    const rowNum = findNiyaphatRowBySeq_(sheet, lastDataRow, seq);
    if (rowNum === -1) throw new Error(`ไม่พบลำดับที่ ${payload && payload.seq} ในชีทนิตยภัต`);

    const f = npNormalizePayload_(payload);
    npWriteRow_(sheet, rowNum, seq, f);
    npAfterWrite_(ss, sheet, {
      action: 'แก้ไขนิตยภัต',
      memberId: seq,
      memberName: f.name,
      item: `${f.position} · ต.${f.tambon}`,
      amount: f.total,
      note: `เดือนละ ${f.monthly} × ${f.months} เดือน · ${f.group}${f.note ? ' · ' + f.note : ''}`
    });
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึกหรือแก้ไขยอดรับนิตยภัตหนึ่งครั้งต่อรายการและเดือน
 * @param {Object} payload {
 *   seq, monthKey, amount, paidDate, paymentMethod?, receiver?, note?,
 *   slipBase64?, slipName?, slipMime?
 * }
 */
function recordNiyaphatPayment(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    if (!payload) throw new Error('ไม่พบข้อมูลการจ่าย');
    const seq = Number(payload.seq);
    if (!Number.isInteger(seq) || seq < 1) throw new Error('ลำดับที่บัญชีไม่ถูกต้อง');
    const month = NP.PERIODS.find(p => p.key === String(payload.monthKey || '').trim());
    if (!month) throw new Error('เดือนไม่อยู่ในรอบบัญชีนิตยภัต 2570');
    const amount = Number(payload.amount);
    if (!Number.isFinite(amount) || amount <= 0) throw new Error('ยอดที่รับต้องเป็นตัวเลขมากกว่า 0');

    const ss = getSpreadsheet_();
    const roster = ensureNiyaphatSheet_(ss);
    const { lastDataRow } = findNiyaphatBounds_(roster);
    const rowNum = findNiyaphatRowBySeq_(roster, lastDataRow, seq);
    if (rowNum === -1) throw new Error(`ไม่พบลำดับที่ ${seq} ในชีทนิตยภัต`);
    const member = roster.getRange(rowNum, 1, 1, NP.COLS).getDisplayValues()[0];
    const memberName = String(member[1] || '').trim();
    const wat = String(member[2] || '').trim();
    const tambon = String(member[3] || '').trim();

    const sheet = ensureNiyaphatPaymentSheet_(ss);
    const colCount = Math.max(sheet.getLastColumn(), NP.PAYMENT_HEADERS.length);
    const headers = sheet.getRange(1, 1, 1, colCount).getDisplayValues()[0];
    const colMap = buildNpPaymentHeaderMap_(headers);
    const seqCol = (colMap['ลำดับที่บัญชี'] !== undefined ? colMap['ลำดับที่บัญชี'] : 0);
    const monthCol = (colMap['รหัสเดือน'] !== undefined ? colMap['รหัสเดือน'] : 1);
    const slipCol = colMap['ลิงก์หลักฐาน'];

    const lastRow = sheet.getLastRow();
    let targetRow = -1;
    let existingSlipUrl = '';
    if (lastRow > 1) {
      const records = sheet.getRange(2, 1, lastRow - 1, colCount).getDisplayValues();
      for (let i = 0; i < records.length; i++) {
        if (Number(records[i][seqCol]) === seq && String(records[i][monthCol] || '').trim() === month.key) {
          targetRow = i + 2;
          existingSlipUrl = slipCol !== undefined ? String(records[i][slipCol] || '').trim() : '';
          break;
        }
      }
    }

    const paidDate = String(payload.paidDate || '').trim() || formatThaiDate_(new Date());
    const paymentMethod = String(payload.paymentMethod || 'เงินสด').trim();
    const receiver = String(payload.receiver || CONFIG.DEFAULT_RECEIVER).trim();
    const note = String(payload.note || '').trim();
    const refNo = `นภ3-2570-${month.key}-${String(seq).padStart(2, '0')}`;
    const uploadedSlipUrl = saveSlipToDriveIfPresent_(payload, refNo, 'หลักฐาน_นิตยภัต', seq);
    const slipUrl = uploadedSlipUrl || existingSlipUrl;
    const recordedAt = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    if (targetRow === -1) {
      targetRow = sheet.getLastRow() + 1;
    }

    const rowData = new Array(colCount).fill('');
    if (lastRow > 1 && targetRow <= lastRow) {
      const existingRow = sheet.getRange(targetRow, 1, 1, colCount).getValues()[0];
      existingRow.forEach((v, idx) => { rowData[idx] = v; });
    }
    const setField = (key, val) => {
      if (colMap[key] !== undefined) rowData[colMap[key]] = val;
    };
    setField('ลำดับที่บัญชี', seq);
    setField('รหัสเดือน', month.key);
    setField('เดือน', month.label);
    setField('ชื่อ - ฉายา', memberName);
    setField('วัด', wat);
    setField('ตำบล', tambon);
    setField('ยอดที่รับ (บาท)', amount);
    setField('วันที่รับ', paidDate);
    setField('ช่องทางชำระ', paymentMethod);
    setField('ผู้รับเงิน', receiver);
    setField('หมายเหตุ', note);
    setField('ลิงก์หลักฐาน', slipUrl);
    setField('เวลาบันทึก', recordedAt);

    if (colMap['รหัสเดือน'] !== undefined) sheet.getRange(targetRow, colMap['รหัสเดือน'] + 1).setNumberFormat('@');
    if (colMap['เดือน'] !== undefined) sheet.getRange(targetRow, colMap['เดือน'] + 1).setNumberFormat('@');
    sheet.getRange(targetRow, 1, 1, colCount).setValues([rowData]);
    if (colMap['ลำดับที่บัญชี'] !== undefined) sheet.getRange(targetRow, colMap['ลำดับที่บัญชี'] + 1).setNumberFormat('0');
    if (colMap['ยอดที่รับ (บาท)'] !== undefined) sheet.getRange(targetRow, colMap['ยอดที่รับ (บาท)'] + 1).setNumberFormat('#,##0');

    appendAuditLog_(ss, {
      action: 'บันทึกยอดรับนิตยภัต',
      memberId: seq,
      memberName,
      item: month.label,
      amount,
      note: `${paidDate} · ${paymentMethod}${note ? ' · ' + note : ''}`
    });
    SpreadsheetApp.flush();
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

/**
 * เพิ่มรายการนิตยภัตใหม่ท้ายตาราง (ลำดับที่ต่อจากเดิม)
 * @param {Object} payload { name, wat, tambon, position, monthly, months, note, group }
 */
function addNiyaphatRow(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const f = npNormalizePayload_(payload);
    const ss = getSpreadsheet_();
    const sheet = ensureNiyaphatSheet_(ss);
    const { lastDataRow, totalRow } = findNiyaphatBounds_(sheet);
    const seq = lastDataRow - NP.DATA_START_ROW + 2;

    sheet.insertRowBefore(totalRow);
    npWriteRow_(sheet, totalRow, seq, f);
    writeNiyaphatTotalRow_(sheet, totalRow);
    npAfterWrite_(ss, sheet, {
      action: 'เพิ่มนิตยภัต',
      memberId: seq,
      memberName: f.name,
      item: `${f.position} · ต.${f.tambon}`,
      amount: f.total,
      note: `เดือนละ ${f.monthly} × ${f.months} เดือน · ${f.group}${f.note ? ' · ' + f.note : ''}`
    });
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบรายการนิตยภัตตามลำดับที่ แล้วเรียงลำดับที่ใหม่
 * @param {number} seq ลำดับที่
 */
function deleteNiyaphatRow(seq) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const sheet = ensureNiyaphatSheet_(ss);
    const { lastDataRow } = findNiyaphatBounds_(sheet);
    const rowNum = findNiyaphatRowBySeq_(sheet, lastDataRow, seq);
    if (rowNum === -1) throw new Error(`ไม่พบลำดับที่ ${seq} ในชีทนิตยภัต`);

    const paymentSheet = ensureNiyaphatPaymentSheet_(ss);
    const paymentLastRow = paymentSheet.getLastRow();
    if (paymentLastRow > 1) {
      const pColCount = Math.max(paymentSheet.getLastColumn(), NP.PAYMENT_HEADERS.length);
      const pHeaders = paymentSheet.getRange(1, 1, 1, pColCount).getDisplayValues()[0];
      const pMap = buildNpPaymentHeaderMap_(pHeaders);
      const seqCol = pMap['ลำดับที่บัญชี'] !== undefined ? pMap['ลำดับที่บัญชี'] : 0;
      const paymentRows = paymentSheet.getRange(2, 1, paymentLastRow - 1, pColCount).getDisplayValues();
      if (paymentRows.some(r => Number(r[seqCol]) === Number(seq))) {
        throw new Error('ลบรายการนี้ไม่ได้ เนื่องจากมีประวัติรับนิตยภัตแล้ว');
      }
      paymentSheet.getRange(2, seqCol + 1, paymentRows.length, 1).setValues(
        paymentRows.map(r => [Number(r[seqCol]) > Number(seq) ? Number(r[seqCol]) - 1 : Number(r[seqCol])])
      );
    }

    const removed = sheet.getRange(rowNum, 1, 1, NP.COLS).getDisplayValues()[0];
    sheet.deleteRow(rowNum);

    const bounds = findNiyaphatBounds_(sheet);
    if (bounds.lastDataRow >= NP.DATA_START_ROW) {
      const n = bounds.lastDataRow - NP.DATA_START_ROW + 1;
      const seqs = [];
      for (let i = 0; i < n; i++) seqs.push([i + 1]);
      sheet.getRange(NP.DATA_START_ROW, 1, n, 1).setValues(seqs);
      formatNiyaphatDataRows_(sheet, NP.DATA_START_ROW, bounds.lastDataRow);
    }
    writeNiyaphatTotalRow_(sheet, bounds.lastDataRow);
    npAfterWrite_(ss, sheet, {
      action: 'ลบนิตยภัต',
      memberId: seq,
      memberName: String(removed[1] || '').trim(),
      item: `${String(removed[4] || '').trim()} · ต.${String(removed[3] || '').trim()}`,
      amount: 0,
      note: String(removed[9] || '').trim()
    });
    return getDashboardData();
  } finally {
    lock.releaseLock();
  }
}
