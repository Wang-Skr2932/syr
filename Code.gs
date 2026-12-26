const SHEET_NAME = 'ชีต1';
const LOG_SHEET_NAME = 'ประวัติการเบิกจ่าย';
const REQ_SHEET_NAME = 'ใบเบิก';
const TIMEZONE = 'Asia/Bangkok';

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('ระบบเบิก-จ่ายยาน้ำ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getInventoryData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('ไม่พบชีตชื่อ: ' + SHEET_NAME);

  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, 11).getValues();
  const displayValues = sheet.getRange(2, 1, lastRow - 1, 11).getDisplayValues();

  const items = [];
  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const disp = displayValues[i];
    const isActive = row[9] === true || String(row[9]).toUpperCase() === 'TRUE';

    if (!row[1] && !row[2]) continue;
    if (!isActive) continue;

    items.push({
      rowNumber: i + 2,
      no: disp[0],
      code: disp[1],
      name: disp[2],
      category: disp[3],
      unit: disp[4],
      min: Number(row[5]) || 0,
      stock: Number(row[6]) || 0,
      toOrder: Number(row[7]) || 0,
      status: disp[8],
      lastUpdated: disp[10]
    });
  }
  return items;
}

function submitTransaction(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);

    const rowNum = Number(payload.rowNumber);
    const qty = Number(payload.qty);
    const type = payload.type;
    const requester = (payload.requester || '').trim();
    const note = (payload.note || '').trim();

    if (!rowNum || rowNum < 2) throw new Error('ข้อมูลแถวไม่ถูกต้อง');
    if (!qty || qty <= 0) throw new Error('กรุณาระบุจำนวนที่มากกว่า 0');
    if (!requester) throw new Error('กรุณาระบุชื่อผู้ทำรายการ');

    const rowData = sheet.getRange(rowNum, 1, 1, 11).getValues()[0];
    const code = String(rowData[1]);
    const name = String(rowData[2]);
    const unit = String(rowData[4]);
    const currentStock = Number(rowData[6]) || 0;

    let newStock = currentStock;
    if (type === 'เบิกออก') {
      if (qty > currentStock) {
        throw new Error(`ไม่สามารถเบิกเกินคงคลังได้ (คงเหลือ ${currentStock} ${unit})`);
      }
      newStock = currentStock - qty;
    } else if (type === 'รับเข้า') {
      newStock = currentStock + qty;
    } else {
      throw new Error('ประเภทรายการไม่ถูกต้อง');
    }

    const formattedDate = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    sheet.getRange(rowNum, 7).setValue(newStock);
    sheet.getRange(rowNum, 11).setValue(formattedDate);
    SpreadsheetApp.flush();

    let logSheet = ss.getSheetByName(LOG_SHEET_NAME);
    if (!logSheet) {
      logSheet = ss.insertSheet(LOG_SHEET_NAME);
      logSheet.appendRow([
        'วัน-เวลา', 'ประเภท', 'รหัสยา', 'รายการเวชภัณฑ์',
        'จำนวน', 'หน่วยนับ', 'คงเหลือเดิม', 'คงเหลือใหม่', 'ผู้ทำรายการ', 'หมายเหตุ'
      ]);
      logSheet.getRange(1, 1, 1, 10)
        .setFontWeight('bold')
        .setBackground('#0f766e')
        .setFontColor('#ffffff');
      logSheet.setFrozenRows(1);
    }

    logSheet.appendRow([
      formattedDate, type, code, name,
      qty, unit, currentStock, newStock, requester, note
    ]);

    return {
      success: true,
      message: `${type} "${name}" จำนวน ${qty} ${unit} เรียบร้อยแล้ว (คงเหลือ ${newStock} ${unit})`
    };
  } finally {
    lock.releaseLock();
  }
}

function getHistoryData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheet = ss.getSheetByName(LOG_SHEET_NAME);
  if (!logSheet || logSheet.getLastRow() < 2) return [];

  const lastRow = logSheet.getLastRow();
  const startRow = Math.max(2, lastRow - 49);
  const numRows = lastRow - startRow + 1;
  const values = logSheet.getRange(startRow, 1, numRows, 10).getDisplayValues();

  return values.reverse().map(r => ({
    timestamp: r[0],
    type: r[1],
    code: r[2],
    name: r[3],
    qty: r[4],
    unit: r[5],
    oldStock: r[6],
    newStock: r[7],
    requester: r[8],
    note: r[9]
  }));
}

/**
 * ส่งออกรายการที่เลือกไปยังชีท "ใบเบิก" และคืนลิงก์ PDF ที่จัดสเกลพอดีหน้า
 */
function exportRequisitionToSheet(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const docNo = String(payload.docNo || '-').trim() || '-';
    const dept = String(payload.dept || '-').trim() || '-';
    const docDate = String(payload.docDate || '').trim() || Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
    const orientation = payload.orientation === 'portrait' ? 'portrait' : 'landscape';
    const items = Array.isArray(payload.items) ? payload.items : [];

    const selected = items.filter(it => Number(it.qty) > 0);
    if (selected.length === 0) {
      throw new Error('กรุณาเลือกรายการและระบุจำนวนขอเบิกอย่างน้อย 1 รายการ');
    }

    let sheet = ss.getSheetByName(REQ_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(REQ_SHEET_NAME);
    }

    sheet.clear();
    sheet.setHiddenGridlines(false);

    sheet.getRange('A1:H1').merge().setValue('ใบเบิกเวชภัณฑ์ (ยาน้ำ)')
      .setFontSize(16).setFontWeight('bold').setHorizontalAlignment('center');

    sheet.getRange('A2:H2').merge()
      .setValue(`เลขที่ใบเบิก: ${docNo}    |    หน่วยงานผู้เบิก: ${dept}    |    วันที่: ${docDate}`)
      .setFontSize(11).setHorizontalAlignment('center').setBackground('#e6f4f1');

    const headers = ['ลำดับ', 'รหัสยา', 'รายการเวชภัณฑ์', 'หน่วยนับ', 'Min', 'คงคลัง', 'จำนวนขอเบิก', 'หมายเหตุ'];
    sheet.getRange(4, 1, 1, 8).setValues([headers])
      .setFontWeight('bold')
      .setBackground('#0f766e')
      .setFontColor('#ffffff')
      .setHorizontalAlignment('center');

    const rows = selected.map((it, idx) => [
      idx + 1,
      String(it.code || ''),
      String(it.name || ''),
      String(it.unit || ''),
      Number(it.min) || 0,
      Number(it.stock) || 0,
      Number(it.qty) || 0,
      String(it.note || '-')
    ]);

    const startRow = 5;
    sheet.getRange(startRow, 1, rows.length, 8).setValues(rows);

    const tableRange = sheet.getRange(4, 1, rows.length + 1, 8);
    tableRange.setBorder(true, true, true, true, true, true, '#334155', SpreadsheetApp.BorderStyle.SOLID);
    sheet.getRange(startRow, 1, rows.length, 1).setHorizontalAlignment('center');
    sheet.getRange(startRow, 2, rows.length, 1).setHorizontalAlignment('center');
    sheet.getRange(startRow, 4, rows.length, 1).setHorizontalAlignment('center');
    sheet.getRange(startRow, 5, rows.length, 3).setHorizontalAlignment('right').setNumberFormat('#,##0');

    const sigRow = startRow + rows.length + 2;
    sheet.getRange(sigRow, 1, 1, 2).merge().setValue('ผู้เบิกเวชภัณฑ์ .................................').setHorizontalAlignment('center');
    sheet.getRange(sigRow, 3, 1, 3).merge().setValue('ผู้ตรวจสอบคลังยา .................................').setHorizontalAlignment('center');
    sheet.getRange(sigRow, 6, 1, 3).merge().setValue('ผู้อนุมัติการเบิก .................................').setHorizontalAlignment('center');

    const dateRow = sigRow + 1;
    sheet.getRange(dateRow, 1, 1, 2).merge().setValue('วันที่ ......./......./.......').setHorizontalAlignment('center');
    sheet.getRange(dateRow, 3, 1, 3).merge().setValue('วันที่ ......./......./.......').setHorizontalAlignment('center');
    sheet.getRange(dateRow, 6, 1, 3).merge().setValue('วันที่ ......./......./.......').setHorizontalAlignment('center');

    const widths = orientation === 'portrait'
      ? [50, 85, 220, 75, 55, 65, 85, 110]
      : [65, 110, 320, 95, 70, 80, 105, 170];
    widths.forEach((w, i) => sheet.setColumnWidth(i + 1, w));

    SpreadsheetApp.flush();

    const gid = sheet.getSheetId();
    const isPortrait = orientation === 'portrait' ? 'true' : 'false';
    const pdfUrl = `${ss.getUrl().replace(/\/edit.*$/, '')}/export?format=pdf`
      + `&gid=${gid}`
      + `&size=A4`
      + `&portrait=${isPortrait}`
      + `&fitw=true`
      + `&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=true&fzr=false`;

    return {
      success: true,
      sheetName: REQ_SHEET_NAME,
      gid,
      count: selected.length,
      spreadsheetUrl: ss.getUrl(),
      pdfUrl
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ปรับยอดคงคลังโดยตรงจากตาราง (อัปเดตคอลัมน์ G และ K + บันทึกประวัติ)
 */
function adjustStockDirect(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('ไม่พบชีตชื่อ: ' + SHEET_NAME);

    const rowNum = Number(payload.rowNumber);
    const newStock = Number(payload.newStock);
    const requester = String(payload.requester || 'แก้ไขตรงจากตาราง').trim();

    if (!rowNum || rowNum < 2) throw new Error('ข้อมูลแถวไม่ถูกต้อง');
    if (isNaN(newStock) || newStock < 0) throw new Error('ยอดคงคลังต้องเป็นตัวเลขตั้งแต่ 0 ขึ้นไป');

    const rowData = sheet.getRange(rowNum, 1, 1, 11).getValues()[0];
    const code = String(rowData[1]);
    const name = String(rowData[2]);
    const unit = String(rowData[4]);
    const currentStock = Number(rowData[6]) || 0;

    if (newStock === currentStock) {
      return { success: true, message: 'ยอดคงคลังไม่เปลี่ยนแปลง' };
    }

    const diff = newStock - currentStock;
    const type = diff > 0 ? 'ปรับเพิ่มคงคลัง' : 'ปรับลดคงคลัง';
    const absQty = Math.abs(diff);
    const formattedDate = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    sheet.getRange(rowNum, 7).setValue(newStock);
    sheet.getRange(rowNum, 11).setValue(formattedDate);
    SpreadsheetApp.flush();

    let logSheet = ss.getSheetByName(LOG_SHEET_NAME);
    if (!logSheet) {
      logSheet = ss.insertSheet(LOG_SHEET_NAME);
      logSheet.appendRow([
        'วัน-เวลา', 'ประเภท', 'รหัสยา', 'รายการเวชภัณฑ์',
        'จำนวน', 'หน่วยนับ', 'คงเหลือเดิม', 'คงเหลือใหม่', 'ผู้ทำรายการ', 'หมายเหตุ'
      ]);
      logSheet.getRange(1, 1, 1, 10)
        .setFontWeight('bold')
        .setBackground('#0f766e')
        .setFontColor('#ffffff');
      logSheet.setFrozenRows(1);
    }

    logSheet.appendRow([
      formattedDate, type, code, name,
      absQty, unit, currentStock, newStock, requester, 'แก้ไขคงคลังโดยตรง'
    ]);

    return {
      success: true,
      message: `อัปเดตคงคลัง "${name}" จาก ${currentStock} เป็น ${newStock} ${unit} แล้ว`
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึกยอดคงคลังที่แก้ไขหลายรายการพร้อมกันในครั้งเดียว
 */
function batchAdjustStock(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('ไม่พบชีตชื่อ: ' + SHEET_NAME);

    const updates = Array.isArray(payload.updates) ? payload.updates : [];
    const requester = String(payload.requester || 'แก้ไขแบบชุดจากหน้าเว็บ').trim();
    if (updates.length === 0) throw new Error('ไม่มีรายการที่เปลี่ยนแปลง');

    let logSheet = ss.getSheetByName(LOG_SHEET_NAME);
    if (!logSheet) {
      logSheet = ss.insertSheet(LOG_SHEET_NAME);
      logSheet.appendRow([
        'วัน-เวลา', 'ประเภท', 'รหัสยา', 'รายการเวชภัณฑ์',
        'จำนวน', 'หน่วยนับ', 'คงเหลือเดิม', 'คงเหลือใหม่', 'ผู้ทำรายการ', 'หมายเหตุ'
      ]);
      logSheet.getRange(1, 1, 1, 10)
        .setFontWeight('bold')
        .setBackground('#0f766e')
        .setFontColor('#ffffff');
      logSheet.setFrozenRows(1);
    }

    const formattedDate = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    let savedCount = 0;

    updates.forEach(u => {
      const rowNum = Number(u.rowNumber);
      const newStock = Number(u.newStock);
      if (!rowNum || rowNum < 2 || isNaN(newStock) || newStock < 0) return;

      const rowData = sheet.getRange(rowNum, 1, 1, 11).getValues()[0];
      const code = String(rowData[1]);
      const name = String(rowData[2]);
      const unit = String(rowData[4]);
      const currentStock = Number(rowData[6]) || 0;
      if (newStock === currentStock) return;

      const diff = newStock - currentStock;
      const type = diff > 0 ? 'ปรับเพิ่มคงคลัง' : 'ปรับลดคงคลัง';

      sheet.getRange(rowNum, 7).setValue(newStock);
      sheet.getRange(rowNum, 11).setValue(formattedDate);

      logSheet.appendRow([
        formattedDate, type, code, name,
        Math.abs(diff), unit, currentStock, newStock, requester, 'บันทึกแบบชุด'
      ]);
      savedCount++;
    });

    SpreadsheetApp.flush();
    return {
      success: true,
      count: savedCount,
      message: `บันทึกยอดคงคลังเรียบร้อยแล้ว ${savedCount} รายการ`
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ดึงรายการเบิกยาของวันนี้จากชีตประวัติ แล้วส่งเข้า LINE Messaging API
 */
function sendTodayWithdrawalsToLine() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const logSheetName = (typeof LOG_SHEET_NAME !== 'undefined') ? LOG_SHEET_NAME : 'ประวัติการเบิกจ่าย';
  const tz = (typeof TIMEZONE !== 'undefined') ? TIMEZONE : 'Asia/Bangkok';

  const logSheet = ss.getSheetByName(logSheetName);
  if (!logSheet) {
    throw new Error('ไม่พบชีตประวัติ: ' + logSheetName);
  }

  const lastRow = logSheet.getLastRow();
  if (lastRow < 2) {
    return pushLineText('📋 สรุปการเบิกยาน้ำวันนี้\nยังไม่มีรายการเบิกออก');
  }

  const todayStr = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const rows = logSheet.getRange(2, 1, lastRow - 1, 10).getValues();

  const todayWithdraws = rows.filter(r => {
    const rawTs = r[0];
    const type = String(r[1] || '').trim();
    let rowDateStr = '';

    if (rawTs instanceof Date && !isNaN(rawTs.getTime())) {
      rowDateStr = Utilities.formatDate(rawTs, tz, 'yyyy-MM-dd');
    } else {
      const s = String(rawTs || '').trim();
      const isoMatch = s.match(/^(\d{4}-\d{2}-\d{2})/);
      const thMatch = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
      if (isoMatch) {
        rowDateStr = isoMatch[1];
      } else if (thMatch) {
        let year = Number(thMatch[3]);
        if (year > 2400) year -= 543;
        rowDateStr = `${year}-${String(thMatch[2]).padStart(2, '0')}-${String(thMatch[1]).padStart(2, '0')}`;
      }
    }

    return rowDateStr === todayStr && type.indexOf('เบิก') !== -1;
  });

  if (todayWithdraws.length === 0) {
    return pushLineText(`📋 สรุปการเบิกยาน้ำวันที่ ${todayStr}\nยังไม่มีรายการเบิกออกวันนี้`);
  }

  const lines = todayWithdraws.map((r, idx) => {
    const code = r[2];
    const name = r[3];
    const qty = r[4];
    const unit = r[5];
    const requester = r[8] || '-';
    return `${idx + 1}. ${name} (${code})\n   เบิก ${qty} ${unit} | ผู้เบิก: ${requester}`;
  });

  const message =
    `📋 สรุปการเบิกยาน้ำวันที่ ${todayStr}\n` +
    `รวม ${todayWithdraws.length} รายการ\n` +
    `------------------------\n` +
    lines.join('\n');

  return pushLineText(message);
}

function pushLineText(text) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('LINE_CHANNEL_ACCESS_TOKEN');
  const to = props.getProperty('LINE_TARGET_ID');

  if (!token || !to) {
    throw new Error('กรุณาตั้งค่า LINE_CHANNEL_ACCESS_TOKEN และ LINE_TARGET_ID ใน Script Properties');
  }

  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      to: to,
      messages: [{ type: 'text', text: String(text).slice(0, 4900) }]
    }),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('ส่ง LINE ไม่สำเร็จ (HTTP ' + code + '): ' + res.getContentText());
  }

  return { success: true, message: 'ส่งสรุปการเบิกยาวันนี้เข้า LINE เรียบร้อยแล้ว' };
}

/**
 * ส่งรายการยาที่ติ๊กเลือกจากหน้าใบเบิกไปแจ้งเตือนใน LINE (Flex Card + Fallback ข้อความ)
 */
function sendRequisitionToLine(payload) {
  const docNo = String((payload && payload.docNo) || '-').trim() || '-';
  const dept = String((payload && payload.dept) || '-').trim() || '-';
  const docDate = String((payload && payload.docDate) || '-').trim() || '-';
  const items = Array.isArray(payload && payload.items) ? payload.items : [];

  if (items.length === 0) {
    throw new Error('กรุณาติ๊กเลือกรายการยาในหน้าใบเบิกอย่างน้อย 1 รายการ');
  }

  const lines = items.map((item, idx) => {
    const name = String(item.name || '').trim();
    const qty = Number(item.qty) || 0;
    const unit = String(item.unit || '').trim();
    const note = String(item.note || '').trim();
    const noteLine = note && note !== '-' ? `\n   หมายเหตุ: ${note}` : '';
    return `${idx + 1}. ${name}\n   จำนวนเบิก: ${qty} ${unit}${noteLine}\n-----------------------------------------`;
  });

  const fallbackText =
    `📦 แจ้งรายการเบิกยาน้ำ\n` +
    `เลขที่ใบเบิก: ${docNo}\n` +
    `หน่วยงาน: ${dept}\n` +
    `วันที่: ${docDate}\n` +
    `รวม ${items.length} รายการ\n` +
    `------------------------\n` +
    lines.join('\n');

  const itemRows = items.slice(0, 30).map((item, idx) => {
    const name = String(item.name || '').trim();
    const code = String(item.code || '').trim();
    const qty = Number(item.qty) || 0;
    const unit = String(item.unit || '').trim();
    const note = String(item.note || '').trim();
    const isZero = qty <= 0;

    const contents = [
      {
        type: 'text',
        text: `${idx + 1}. ${name}`,
        wrap: true,
        size: 'sm',
        weight: 'bold',
        color: '#0f172a'
      }
    ];

    if (code) {
      contents.push({
        type: 'text',
        text: `รหัส: ${code}`,
        size: 'xs',
        color: '#64748b',
        margin: 'xs'
      });
    }

    contents.push({
      type: 'box',
      layout: 'horizontal',
      margin: 'sm',
      contents: [
        {
          type: 'text',
          text: 'จำนวนเบิก',
          size: 'xs',
          color: '#475569',
          flex: 1
        },
        {
          type: 'text',
          text: `${qty} ${unit}`,
          size: 'sm',
          weight: 'bold',
          align: 'end',
          color: isZero ? '#b45309' : '#0f766e',
          flex: 1
        }
      ]
    });

    if (note && note !== '-') {
      contents.push({
        type: 'text',
        text: `หมายเหตุ: ${note}`,
        wrap: true,
        size: 'xs',
        color: '#64748b',
        margin: 'xs'
      });
    }

    return {
      type: 'box',
      layout: 'vertical',
      paddingAll: '10px',
      backgroundColor: isZero ? '#fffbeb' : '#f8fafc',
      cornerRadius: '8px',
      contents: contents
    };
  });

  const flexBubble = {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box',
      layout: 'vertical',
      paddingAll: '16px',
      backgroundColor: '#0f766e',
      contents: [
        {
          type: 'text',
          text: '📦 แจ้งรายการเบิกยาน้ำ',
          weight: 'bold',
          size: 'lg',
          color: '#ffffff'
        },
        {
          type: 'text',
          text: `รวม ${items.length} รายการ  •  วันที่ ${docDate}`,
          size: 'xs',
          color: '#ccfbf1',
          margin: 'xs'
        }
      ]
    },
    body: {
      type: 'box',
      layout: 'vertical',
      spacing: 'sm',
      paddingAll: '14px',
      contents: [
        {
          type: 'box',
          layout: 'vertical',
          paddingAll: '10px',
          backgroundColor: '#e6f4f1',
          cornerRadius: '8px',
          spacing: 'xs',
          contents: [
            {
              type: 'box',
              layout: 'horizontal',
              contents: [
                { type: 'text', text: 'เลขที่ใบเบิก', size: 'xs', color: '#475569', flex: 2 },
                { type: 'text', text: docNo, size: 'xs', weight: 'bold', color: '#0f172a', align: 'end', flex: 3 }
              ]
            },
            {
              type: 'box',
              layout: 'horizontal',
              contents: [
                { type: 'text', text: 'หน่วยงาน', size: 'xs', color: '#475569', flex: 2 },
                { type: 'text', text: dept, size: 'xs', weight: 'bold', color: '#0f172a', align: 'end', flex: 3, wrap: true }
              ]
            }
          ]
        },
        {
          type: 'separator',
          margin: 'sm'
        },
        {
          type: 'box',
          layout: 'vertical',
          spacing: 'sm',
          contents: itemRows
        }
      ]
    },
    footer: {
      type: 'box',
      layout: 'vertical',
      paddingAll: '10px',
      backgroundColor: '#f1f5f9',
      contents: [
        {
          type: 'text',
          text: 'ระบบเบิก-จ่ายยาน้ำ • เวชภัณฑ์เด็ก',
          size: 'xxs',
          color: '#64748b',
          align: 'center'
        }
      ]
    }
  };

  return pushLineRequisitionFlex(fallbackText.slice(0, 400), flexBubble);
}

function pushLineRequisitionFlex(altText, bubble) {
  const props = PropertiesService.getScriptProperties();
  const token = props.getProperty('LINE_CHANNEL_ACCESS_TOKEN');
  const to = props.getProperty('LINE_TARGET_ID');

  if (!token || !to) {
    throw new Error('กรุณาตั้งค่า LINE_CHANNEL_ACCESS_TOKEN และ LINE_TARGET_ID ใน Script Properties');
  }

  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      to: to,
      messages: [
        {
          type: 'flex',
          altText: altText,
          contents: bubble
        }
      ]
    }),
    muteHttpExceptions: true
  });

  const code = res.getResponseCode();
  if (code < 200 || code >= 300) {
    throw new Error('ส่ง LINE ไม่สำเร็จ (HTTP ' + code + '): ' + res.getContentText());
  }

  return { success: true, message: 'ส่งการ์ดแจ้งเตือนรายการเบิกยาเข้า LINE เรียบร้อยแล้ว' };
}
/**
 * รับยาเข้าคลังหลายรายการพร้อมกันในครั้งเดียว
 */
function batchReceiveStock(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('ไม่พบชีตชื่อ: ' + SHEET_NAME);

    const receipts = Array.isArray(payload && payload.receipts) ? payload.receipts : [];
    const requester = String((payload && payload.requester) || 'รับเข้าแบบชุด').trim() || 'รับเข้าแบบชุด';
    const note = String((payload && payload.note) || 'รับเข้าแบบชุด').trim();

    if (receipts.length === 0) {
      throw new Error('ไม่มีรายการที่ระบุจำนวนรับเข้า');
    }

    let logSheet = ss.getSheetByName(LOG_SHEET_NAME);
    if (!logSheet) {
      logSheet = ss.insertSheet(LOG_SHEET_NAME);
      logSheet.appendRow([
        'วัน-เวลา', 'ประเภท', 'รหัสยา', 'รายการเวชภัณฑ์',
        'จำนวน', 'หน่วยนับ', 'คงเหลือเดิม', 'คงเหลือใหม่', 'ผู้ทำรายการ', 'หมายเหตุ'
      ]);
      logSheet.getRange(1, 1, 1, 10)
        .setFontWeight('bold')
        .setBackground('#0f766e')
        .setFontColor('#ffffff');
      logSheet.setFrozenRows(1);
    }

    const formattedDate = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
    let savedCount = 0;

    receipts.forEach(item => {
      const rowNum = Number(item.rowNumber);
      const qty = Number(item.qty);
      if (!rowNum || rowNum < 2 || isNaN(qty) || qty <= 0) return;

      const rowData = sheet.getRange(rowNum, 1, 1, 11).getValues()[0];
      const code = String(rowData[1]);
      const name = String(rowData[2]);
      const unit = String(rowData[4]);
      const currentStock = Number(rowData[6]) || 0;
      const newStock = currentStock + qty;

      sheet.getRange(rowNum, 7).setValue(newStock);
      sheet.getRange(rowNum, 11).setValue(formattedDate);

      logSheet.appendRow([
        formattedDate, 'รับเข้า', code, name,
        qty, unit, currentStock, newStock, requester, note
      ]);
      savedCount++;
    });

    SpreadsheetApp.flush();
    return {
      success: true,
      count: savedCount,
      message: `รับยาเข้าคลังเรียบร้อยแล้ว ${savedCount} รายการ`
    };
  } finally {
    lock.releaseLock();
  }
}
/**
 * แก้ไขข้อมูลหลักของรายการยาใน "ชีต1"
 */
function updateInventoryItem(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('ไม่พบชีตชื่อ: ' + SHEET_NAME);

    const rowNum = Number(payload && payload.rowNumber);
    const code = String((payload && payload.code) || '').trim();
    const name = String((payload && payload.name) || '').trim();
    const unit = String((payload && payload.unit) || '').trim();
    const minVal = Number(payload && payload.min);
    const isActive = payload && payload.isActive !== false;

    if (!rowNum || rowNum < 2) throw new Error('ข้อมูลแถวไม่ถูกต้อง');
    if (!code && !name) throw new Error('กรุณาระบุรหัสยาหรือชื่อเวชภัณฑ์');
    if (isNaN(minVal) || minVal < 0) throw new Error('ค่า Min ต้องเป็นตัวเลขตั้งแต่ 0 ขึ้นไป');

    const formattedDate = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');

    sheet.getRange(rowNum, 2).setValue(code);
    sheet.getRange(rowNum, 3).setValue(name);
    sheet.getRange(rowNum, 5).setValue(unit);
    sheet.getRange(rowNum, 6).setValue(minVal);
    sheet.getRange(rowNum, 10).setValue(isActive);
    sheet.getRange(rowNum, 11).setValue(formattedDate);
    SpreadsheetApp.flush();

    return { success: true, message: `แก้ไขรายการ "${name || code}" เรียบร้อยแล้ว` };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ลบรายการยา (ค่าเริ่มต้น: ปิดใช้งานในคอลัมน์ J เพื่อรักษาประวัติ)
 */
function deleteInventoryItem(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('ไม่พบชีตชื่อ: ' + SHEET_NAME);

    const rowNum = Number(payload && payload.rowNumber);
    const hardDelete = Boolean(payload && payload.hardDelete);
    if (!rowNum || rowNum < 2) throw new Error('ข้อมูลแถวไม่ถูกต้อง');

    const name = String(sheet.getRange(rowNum, 3).getDisplayValue() || '').trim();

    if (hardDelete) {
      sheet.deleteRow(rowNum);
    } else {
      const formattedDate = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd HH:mm:ss');
      sheet.getRange(rowNum, 10).setValue(false);
      sheet.getRange(rowNum, 11).setValue(formattedDate);
    }
    SpreadsheetApp.flush();

    return {
      success: true,
      message: hardDelete
        ? `ลบแถวรายการ "${name}" ออกจากชีตแล้ว`
        : `ซ่อน/ปิดใช้งานรายการ "${name}" เรียบร้อยแล้ว`
    };
  } finally {
    lock.releaseLock();
  }
}