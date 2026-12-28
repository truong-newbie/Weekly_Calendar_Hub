/**
 * Setup.gs — Cài đặt 1-CLICK cho Calendar Coach (Weekly_Calendar_Hub)
 * Tạo 1 Google Sheet trắng -> dán Code.gs -> chạy initCalendarSheet()
 * Tự động dựng đủ 4 tab đẹp (TongQuan + biểu đồ, Tasks_Eisenhower, DriftLog, Config).
 */

function applyCalBorder_(range, colorHex) {
  range.setBorder(true, true, true, true, true, true, colorHex || '#CBD5E1', SpreadsheetApp.BorderStyle.SOLID);
}

/**
 * TỰ ĐỘNG tìm & lưu TELEGRAM_CHAT_ID từ tin nhắn gần nhất ("hi") bạn gửi cho Bot.
 * Người dùng KHÔNG cần mở URL JSON getUpdates thủ công nữa!
 */
function findMyChatId() {
  const props = PropertiesService.getScriptProperties();
  const token = String(props.getProperty('CAL_BOT_TOKEN') || '').trim();
  if (!token) {
    throw new Error('Hãy điền CAL_BOT_TOKEN trong Cài đặt dự án -> Thuộc tính của tập lệnh trước!');
  }
  const url = 'https://api.telegram.org/bot' + token + '/getUpdates?timeout=0&limit=10';
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
  const data = JSON.parse(res.getContentText() || '{}');
  if (!data || !data.ok || !Array.isArray(data.result) || !data.result.length) {
    throw new Error('Chưa thấy tin nhắn nào gửi tới Bot. Hãy mở Bot trên Telegram, bấm Start và nhắn "hi", rồi bấm Chạy lại!');
  }
  for (let i = data.result.length - 1; i >= 0; i--) {
    const upd = data.result[i];
    const msg = upd.message || upd.edited_message;
    if (msg && msg.chat && msg.chat.id !== undefined) {
      const id = String(msg.chat.id);
      props.setProperty('TELEGRAM_CHAT_ID', id);
      Logger.log('✅ Đã tự động tìm & lưu TELEGRAM_CHAT_ID = ' + id);
      return id;
    }
  }
  throw new Error('Chưa đọc được chat_id. Hãy nhắn "hi" trực tiếp cho Bot rồi chạy lại!');
}

/**
 * HÀM CÀI ĐẶT 1-CLICK DUY NHẤT (nằm đầu file Code.gs để không cần mở dropdown chọn hàm!)
 * Tự động: (1) Dựng đủ 4 tab đẹp -> (2) Tự tìm Chat ID nếu trống -> (3) Bật Polling 1 phút + nhắc 21:00.
 */
function setupAll() {
  initCalendarSheet();
  const secrets = getCalSecrets_();
  if (!secrets.botToken) {
    Logger.log('⚠️ Đã dựng xong 4 tab đẹp! Hãy điền CAL_BOT_TOKEN trong Cài đặt dự án -> Thuộc tính của tập lệnh, nhắn "hi" cho Bot, rồi bấm Chạy setupAll() lại 1 lần để bật Bot.');
    return;
  }
  if (!secrets.chatId) {
    findMyChatId();
  }
  switchToPollingMode();
  setupEveningTrigger();
  Logger.log('🎉 Hoàn tất cài đặt Weekly_Calendar_Hub! Bạn có thể nhắn "hl ..." hoặc "today" vào Bot Telegram ngay.');
}

function initCalendarSheet() {
  const ss = getCalSpreadsheet_();
  ss.setSpreadsheetLocale('vi_VN');
  ss.setSpreadsheetTimeZone('Asia/Ho_Chi_Minh');

  const NAVY = '#0F172A';
  const BLUE = '#2563EB';
  const BLUE_TXT = '#1D4ED8';
  const BLUE_BG = '#EFF6FF';
  const SUB_BG = '#E2E8F0';
  const SLATE_BG = '#F8FAFC';
  const WHITE = '#FFFFFF';
  const MUTED = '#64748B';
  const GREEN_BG = '#ECFDF5';
  const GREEN_TXT = '#065F46';
  const AMBER_BG = '#FFFBEB';
  const AMBER_TXT = '#92400E';
  const RED_BG = '#FEF2F2';
  const RED_TXT = '#991B1B';
  const GRAY_BG = '#F1F5F9';

  function ensureTab(name, color, hideGrid) {
    let sh = ss.getSheetByName(name);
    let created = false;
    if (!sh) {
      sh = ss.insertSheet(name);
      created = true;
    }
    if (color) sh.setTabColor(color);
    if (hideGrid !== undefined) sh.setHiddenGridlines(hideGrid);
    return { sheet: sh, created: created };
  }

  // ==================== 1. CONFIG ====================
  const cfgObj = ensureTab('Config', '#64748B', false);
  const cfg = cfgObj.sheet;
  if (cfgObj.created || cfg.getLastRow() === 0) {
    cfg.clear();
    cfg.getRange('A1:C7').setValues([
      ['Key', 'Value', 'Mô tả'],
      ['TIMEZONE', 'Asia/Ho_Chi_Minh', 'Múi giờ Việt Nam'],
      ['EDITABLE_CALENDARS', 'personal,work,study,read', 'Các lịch được phép chèn checklist, nhân bản & chữa lành'],
      ['LOCKED_CALENDARS', 'important,classroom', 'Vùng cấm tuyệt đối — Bot KHÔNG BAO GIỜ sửa/dời'],
      ['WIP_LIMIT_Q12', 4, 'Cảnh báo mềm nếu Q1 + Q2 trong ngày vượt số này'],
      ['MIN_FLOOR_MINUTES', 15, 'Mức sàn phút khi gõ lệnh "san" chống đứt mạch'],
      ['EVENING_CHECK_HOUR', 21, 'Giờ gửi nhắc Shut-down Ritual mỗi tối (21:00)']
    ]);
    cfg.setFrozenRows(1);
    cfg.setRowHeight(1, 32);
    cfg.setColumnWidth(1, 210); cfg.setColumnWidth(2, 220); cfg.setColumnWidth(3, 420);
    cfg.getRange('A1:C1').setBackground(NAVY).setFontColor(WHITE).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
    cfg.getRange('B4').setBackground(RED_BG).setFontColor(RED_TXT).setFontWeight('bold');
    applyCalBorder_(cfg.getRange('A1:C7'), '#CBD5E1');
  }

  // ==================== 2. TASKS_EISENHOWER ====================
  const tkObj = ensureTab('Tasks_Eisenhower', '#2563EB', false);
  const tk = tkObj.sheet;
  if (tkObj.created || tk.getLastRow() === 0) {
    tk.clear();
    tk.getRange('A1:I1').setValues([['TaskID', 'Date', 'Quadrant', 'Highlight', 'Title', 'TargetBlock', 'Status', 'CalEventID', 'Source']]);
    tk.setFrozenRows(1);
    tk.setRowHeight(1, 32);
    [155, 105, 90, 90, 260, 145, 95, 175, 90].forEach((w, i) => tk.setColumnWidth(i + 1, w));
    tk.getRange('A1:I1').setBackground(NAVY).setFontColor(WHITE).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
    tk.getRange('B2:B1000').setNumberFormat('yyyy-mm-dd').setHorizontalAlignment('center');
    tk.getRange('C2:D1000').setHorizontalAlignment('center');
    tk.getRange('G2:G1000').setHorizontalAlignment('center');

    tk.getRange('C2:C1000').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['Q1', 'Q2', 'Q3', 'Q4'], true).build()
    );
    tk.getRange('G2:G1000').setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(['Todo', 'Done', 'Moved', 'Dropped'], true).build()
    );

    const qRange = tk.getRange('C2:C1000');
    const sRange = tk.getRange('G2:G1000');
    const rules = [
      [qRange, 'Q1', RED_BG, RED_TXT],
      [qRange, 'Q2', BLUE_BG, BLUE_TXT],
      [qRange, 'Q3', AMBER_BG, AMBER_TXT],
      [qRange, 'Q4', GRAY_BG, MUTED],
      [sRange, 'Done', GREEN_BG, GREEN_TXT],
      [sRange, 'Todo', AMBER_BG, AMBER_TXT]
    ].map(r =>
      SpreadsheetApp.newConditionalFormatRule()
        .whenTextEqualTo(r[1])
        .setBackground(r[2])
        .setFontColor(r[3])
        .setBold(true)
        .setRanges([r[0]])
        .build()
    );
    tk.setConditionalFormatRules(rules);
  }

  // ==================== 3. DRIFT LOG ====================
  const drObj = ensureTab('DriftLog', '#F59E0B', false);
  const dr = drObj.sheet;
  if (drObj.created || dr.getLastRow() === 0) {
    dr.clear();
    dr.getRange('A1:G1').setValues([['Date', 'Weekday', 'OriginalSlot', 'EventTitle', 'Action', 'NewSlot', 'Reason']]);
    dr.setFrozenRows(1);
    dr.setRowHeight(1, 32);
    [105, 95, 115, 220, 105, 115, 240].forEach((w, i) => dr.setColumnWidth(i + 1, w));
    dr.getRange('A1:G1').setBackground(NAVY).setFontColor(WHITE).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
    dr.getRange('A2:A1000').setNumberFormat('yyyy-mm-dd').setHorizontalAlignment('center');
  }

  // ==================== 4. TONG QUAN (DASHBOARD + CHART) ====================
  const tqObj = ensureTab('TongQuan', BLUE, true);
  const tq = tqObj.sheet;
  if (tqObj.created || tq.getLastRow() === 0) {
    tq.clear();
    const wStart = 'TEXT(TODAY()-6;"yyyy-mm-dd")';
    const wEnd = 'TEXT(TODAY();"yyyy-mm-dd")';

    tq.getRange('A1:E14').setValues([
      ['CALENDAR COACH — TỔNG QUAN LỊCH TUẦN & EISENHOWER (7 NGÀY)', '', '', '', ''],
      ['Lệnh Bot Telegram: q1/q2/q3/q4 ... @tên khối · hl ... · today · xong · clone · doi 14h-16h · san · drift', '', '', '', ''],
      ['', '', '', '', ''],
      ['TỶ LỆ HIGHLIGHT (7 NGÀY)', 'Q1 + Q2 XONG (7 NGÀY)', 'VIỆC ĐANG MỞ HÔM NAY', 'SỐ LẦN VỠ LỊCH (7 NGÀY)', 'KHUNG GIỜ HAY VỠ NHẤT'],
      [
        '=IFERROR(COUNTIFS(Tasks_Eisenhower!D2:D;"YES";Tasks_Eisenhower!G2:G;"Done";Tasks_Eisenhower!B2:B;">="&' + wStart + ')/MAX(1;COUNTIFS(Tasks_Eisenhower!D2:D;"YES";Tasks_Eisenhower!B2:B;">="&' + wStart + '));0)',
        '=COUNTIFS(Tasks_Eisenhower!C2:C;"Q1";Tasks_Eisenhower!G2:G;"Done";Tasks_Eisenhower!B2:B;">="&' + wStart + ')+COUNTIFS(Tasks_Eisenhower!C2:C;"Q2";Tasks_Eisenhower!G2:G;"Done";Tasks_Eisenhower!B2:B;">="&' + wStart + ')',
        '=COUNTIFS(Tasks_Eisenhower!G2:G;"Todo";Tasks_Eisenhower!B2:B;TEXT(TODAY();"yyyy-mm-dd"))',
        '=COUNTIFS(DriftLog!A2:A;">="&' + wStart + ';DriftLog!A2:A;"<="&' + wEnd + ')',
        '=IFERROR(INDEX(DriftLog!C2:C;MATCH(MAX(INDEX(COUNTIF(DriftLog!C2:C;DriftLog!C2:C);0));INDEX(COUNTIF(DriftLog!C2:C;DriftLog!C2:C);0);0));"Chưa có")'
      ],
      ['Mục tiêu ≥ 70% (5/7 ngày)', 'Việc quan trọng tạo đột phá', 'Giữ Q1+Q2 ≤ 4 việc/ngày', 'Dời / Thu sàn / Bể lịch', 'Gợi ý chỉnh lich-mau-tuan'],
      ['', '', '', '', ''],
      ['PHÂN BỔ MA TRẬN EISENHOWER (7 NGÀY QUA)', '', '', '', ''],
      ['Ô Ma trận', 'Ý nghĩa', 'Tổng số việc', 'Đã xong', 'Tỷ lệ hoàn thành'],
      ['Q1', 'Quan trọng + Gấp (Làm ngay)', '=COUNTIFS(Tasks_Eisenhower!C2:C;"Q1";Tasks_Eisenhower!B2:B;">="&' + wStart + ')', '=COUNTIFS(Tasks_Eisenhower!C2:C;"Q1";Tasks_Eisenhower!G2:G;"Done";Tasks_Eisenhower!B2:B;">="&' + wStart + ')', '=IF(C10>0;D10/C10;0)'],
      ['Q2', 'Quan trọng + Chưa gấp (Đột phá)', '=COUNTIFS(Tasks_Eisenhower!C2:C;"Q2";Tasks_Eisenhower!B2:B;">="&' + wStart + ')', '=COUNTIFS(Tasks_Eisenhower!C2:C;"Q2";Tasks_Eisenhower!G2:G;"Done";Tasks_Eisenhower!B2:B;">="&' + wStart + ')', '=IF(C11>0;D11/C11;0)'],
      ['Q3', 'Gấp + Không quan trọng (Gom batch)', '=COUNTIFS(Tasks_Eisenhower!C2:C;"Q3";Tasks_Eisenhower!B2:B;">="&' + wStart + ')', '=COUNTIFS(Tasks_Eisenhower!C2:C;"Q3";Tasks_Eisenhower!G2:G;"Done";Tasks_Eisenhower!B2:B;">="&' + wStart + ')', '=IF(C12>0;D12/C12;0)'],
      ['Q4', 'Không quan trọng (Cắt bỏ / Backlog)', '=COUNTIFS(Tasks_Eisenhower!C2:C;"Q4";Tasks_Eisenhower!B2:B;">="&' + wStart + ')', '=COUNTIFS(Tasks_Eisenhower!C2:C;"Q4";Tasks_Eisenhower!G2:G;"Done";Tasks_Eisenhower!B2:B;">="&' + wStart + ')', '=IF(C13>0;D13/C13;0)'],
      ['TỔNG', 'Tất cả 4 ô', '=SUM(C10:C13)', '=SUM(D10:D13)', '=IF(C14>0;D14/C14;0)']
    ]);

    tq.getRange('A1:E1').merge().setBackground(NAVY).setFontColor(WHITE).setFontWeight('bold').setFontSize(14).setVerticalAlignment('middle');
    tq.getRange('A2:E2').merge().setBackground(SUB_BG).setFontStyle('italic').setFontSize(9).setVerticalAlignment('middle');
    tq.getRange('A4:E6').setBackground(SLATE_BG).setHorizontalAlignment('center').setVerticalAlignment('middle');
    tq.getRange('A4:A6').setBackground(GREEN_BG);
    tq.getRange('D4:E6').setBackground(AMBER_BG);
    tq.getRange('A4:E4').setFontColor(MUTED).setFontWeight('bold').setFontSize(8);
    tq.getRange('A5:E5').setFontWeight('bold').setFontSize(14).setFontColor(NAVY);
    tq.getRange('A5').setNumberFormat('0%').setFontColor(GREEN_TXT);
    tq.getRange('A6:E6').setFontColor(MUTED).setFontSize(8);
    applyCalBorder_(tq.getRange('A4:E6'), '#CBD5E1');

    tq.getRange('A8:E8').merge().setBackground(BLUE_BG).setFontWeight('bold').setVerticalAlignment('middle');
    tq.getRange('A9:E9').setBackground(NAVY).setFontColor(WHITE).setFontWeight('bold').setHorizontalAlignment('center').setVerticalAlignment('middle');
    tq.getRange('A10:A14').setHorizontalAlignment('center').setFontWeight('bold');
    tq.getRange('C10:D14').setHorizontalAlignment('center').setNumberFormat('#,##0');
    tq.getRange('E10:E14').setHorizontalAlignment('center').setNumberFormat('0%').setFontWeight('bold');
    tq.getRange('A14:E14').setBackground(BLUE_BG).setFontWeight('bold');
    applyCalBorder_(tq.getRange('A9:E14'), '#CBD5E1');

    [175, 230, 150, 150, 175].forEach((w, i) => tq.setColumnWidth(i + 1, w));
    tq.setRowHeight(1, 46); tq.setRowHeight(2, 24); tq.setRowHeight(4, 24); tq.setRowHeight(5, 42);
    tq.setRowHeight(6, 22); tq.setRowHeight(8, 30); tq.setRowHeight(9, 30);

    const chart = tq.newChart()
      .setChartType(Charts.ChartType.COLUMN)
      .addRange(tq.getRange('A9:D13'))
      .setNumHeaders(1)
      .setOption('title', 'Tổng việc vs Đã xong theo Ma trận Eisenhower (7 ngày)')
      .setOption('legend', { position: 'top' })
      .setOption('colors', ['#CBD5E1', '#2563EB'])
      .setOption('width', 760)
      .setOption('height', 260)
      .setPosition(16, 1, 0, 0)
      .build();
    tq.insertChart(chart);
  }

  ['TongQuan', 'Tasks_Eisenhower', 'DriftLog', 'Config'].forEach((name, idx) => {
    const sh = ss.getSheetByName(name);
    if (sh) {
      ss.setActiveSheet(sh);
      ss.moveActiveSheet(idx + 1);
    }
  });
  ss.setActiveSheet(ss.getSheetByName('TongQuan'));

  ['Sheet1', 'Trang tính1'].forEach(defName => {
    const def = ss.getSheetByName(defName);
    if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(def);
    }
  });

  SpreadsheetApp.flush();
  Logger.log('✅ Đã dựng xong Full 4 tab đẹp của Weekly_Calendar_Hub (TongQuan, Tasks_Eisenhower, DriftLog, Config)!');
}

function switchToPollingMode() {
  const secrets = getCalSecrets_();
  if (!secrets.botToken) {
    throw new Error('Cần điền CAL_BOT_TOKEN trong Thuộc tính của tập lệnh (Script Properties) trước.');
  }
  const delUrl =
    'https://api.telegram.org/bot' +
    secrets.botToken +
    '/deleteWebhook?drop_pending_updates=true';
  const res = UrlFetchApp.fetch(delUrl, { muteHttpExceptions: true });
  Logger.log('deleteWebhook: ' + res.getContentText());

  PropertiesService.getScriptProperties().deleteProperty('LAST_CAL_UPDATE_ID');

  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'pollCalendarTelegram') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
  ScriptApp.newTrigger('pollCalendarTelegram')
    .timeBased()
    .everyMinutes(1)
    .create();

  Logger.log('✅ Đã bật Polling Mode cho Calendar Coach Bot (1 phút/lần).');
}

function setupEveningTrigger() {
  removeEveningTrigger();
  const cfg = getCalConfig_();
  ScriptApp.newTrigger('sendEveningCheck')
    .timeBased()
    .everyDays(1)
    .atHour(cfg.EVENING_CHECK_HOUR || 21)
    .inTimezone(cfg.TIMEZONE)
    .create();
  Logger.log('✅ Đã bật nhắc Shut-down Ritual lúc ' + (cfg.EVENING_CHECK_HOUR || 21) + ':00.');
}

function removeEveningTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (let i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'sendEveningCheck') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }
}
