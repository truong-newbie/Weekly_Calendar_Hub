/**
 * Calendar-Coach (Weekly_Calendar_Hub) — All-in-One Code.gs (3 bước cài: Dán file -> Điền CAL_BOT_TOKEN -> Bấm Chạy setupAll)
 * KHÔNG lưu token/API key vào mã nguồn; mọi khóa lưu trong Script Properties của chính bạn.
 */

// ==================== Setup.gs ====================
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

// ==================== Config.gs ====================
/**
 * Config.gs — Cấu hình độc lập cho Calendar Coach (Weekly_Calendar_Hub)
 * KHÔNG lưu token/API key vào mã nguồn; mọi khóa lưu trong Script Properties.
 */

const HARD_LOCKED_CALENDARS_ = ['important', 'classroom'];

function getCalSecrets_() {
  const props = PropertiesService.getScriptProperties();
  return {
    botToken: String(props.getProperty('CAL_BOT_TOKEN') || '').trim(),
    chatId: String(props.getProperty('TELEGRAM_CHAT_ID') || '').trim(),
    llmApiKey: String(props.getProperty('LLM_API_KEY') || '').trim(),
    llmModel: String(props.getProperty('LLM_MODEL') || 'gemini-2.5-flash-lite').trim()
  };
}

function getCalSpreadsheet_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function parseCsvList_(raw, fallbackList) {
  const s = String(raw || '').trim();
  if (!s) return fallbackList.slice();
  return s.split(',').map(x => x.trim().toLowerCase()).filter(Boolean);
}

function getCalConfig_() {
  const cfg = {
    TIMEZONE: 'Asia/Ho_Chi_Minh',
    EDITABLE_CALENDARS: ['personal', 'work', 'study', 'read'],
    LOCKED_CALENDARS: HARD_LOCKED_CALENDARS_.slice(),
    WIP_LIMIT_Q12: 4,
    MIN_FLOOR_MINUTES: 15,
    EVENING_CHECK_HOUR: 21
  };
  try {
    const sheet = getCalSpreadsheet_().getSheetByName('Config');
    if (sheet) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        const k = String(rows[i][0] || '').trim();
        const v = String(rows[i][1] || '').trim();
        if (!k || !v) continue;
        if (k === 'EDITABLE_CALENDARS') {
          cfg.EDITABLE_CALENDARS = parseCsvList_(v, cfg.EDITABLE_CALENDARS);
        } else if (k === 'LOCKED_CALENDARS') {
          const custom = parseCsvList_(v, []);
          cfg.LOCKED_CALENDARS = Array.from(new Set(HARD_LOCKED_CALENDARS_.concat(custom)));
        } else if (k === 'WIP_LIMIT_Q12' || k === 'MIN_FLOOR_MINUTES' || k === 'EVENING_CHECK_HOUR') {
          const n = parseInt(v, 10);
          if (!isNaN(n) && n > 0) cfg[k] = n;
        } else {
          cfg[k] = v;
        }
      }
    }
  } catch (e) {
    Logger.log('getCalConfig_ fallback: ' + e);
  }
  return cfg;
}

/**
 * HARD GUARD: Bất kỳ lịch nào khớp Important / Classroom (hoặc nằm trong LOCKED_CALENDARS)
 * đều bị khóa tuyệt đối — KHÔNG BAO GIỜ bị sửa, dời hay nhân bản.
 */
function isLockedCalendar_(calName, calId, cfg) {
  const hay = (String(calName || '') + ' ' + String(calId || '')).toLowerCase();
  const locked = (cfg && Array.isArray(cfg.LOCKED_CALENDARS))
    ? Array.from(new Set(HARD_LOCKED_CALENDARS_.concat(cfg.LOCKED_CALENDARS)))
    : HARD_LOCKED_CALENDARS_;
  return locked.some(token => token && hay.indexOf(token) !== -1);
}

function isEditableCalendar_(calName, calId, cfg) {
  if (isLockedCalendar_(calName, calId, cfg)) return false;
  const hay = (String(calName || '') + ' ' + String(calId || '')).toLowerCase();
  const editable = (cfg && Array.isArray(cfg.EDITABLE_CALENDARS) && cfg.EDITABLE_CALENDARS.length)
    ? cfg.EDITABLE_CALENDARS
    : ['personal', 'work', 'study', 'read'];
  return editable.some(token => token && hay.indexOf(token) !== -1);
}

// ==================== Parser.gs ====================
/**
 * Parser.gs — Bộ phân tích lệnh 2 tầng (Rule tức thì 0đ + Gemini AI tùy chọn)
 * Hỗ trợ: q1, q2, q3, q4, hl (Highlight), @tên khối, doi 14h-16h, san, clone, xong, be, drift, today, help
 */

function parseTimeTokenToMinutes_(tok) {
  const s = String(tok || '').trim().toLowerCase();
  const m = s.match(/^(\d{1,2})(?:[:h](\d{1,2})?)?$/);
  if (!m) return -1;
  const hh = parseInt(m[1], 10);
  const mm = m[2] ? parseInt(m[2], 10) : 0;
  if (hh < 0 || hh > 23 || mm < 0 || mm > 59) return -1;
  return hh * 60 + mm;
}

function formatMinutesHHMM_(mins) {
  const h = Math.floor(mins / 60);
  const m = mins % 60;
  return String(h).padStart(2, '0') + ':' + String(m).padStart(2, '0');
}

function extractTargetBlock_(text) {
  const m = String(text || '').match(/@([^@]+)$/);
  if (!m) return { cleanTitle: String(text || '').trim(), targetBlock: '' };
  const target = m[1].trim();
  const title = String(text || '').slice(0, m.index).trim();
  return { cleanTitle: title, targetBlock: target };
}

function parseCalendarCommand_(rawText) {
  const text = String(rawText || '').trim();
  if (!text) return null;
  const lower = text.toLowerCase();

  if (lower === '/start' || lower === '/help' || lower === 'help') return { cmd: 'help' };
  if (lower === 'today' || lower === '/today' || lower === 'list' || lower === '/list') return { cmd: 'today' };
  if (lower === 'con' || lower === '/con' || lower === 'chua' || lower === 'pending') return { cmd: 'con' };
  if (lower === 'mai' || lower === '/mai' || lower === 'tomorrow') return { cmd: 'mai' };
  if (lower === 'clone' || lower === '/clone') return { cmd: 'clone' };
  if (lower === 'drift' || lower === '/drift') return { cmd: 'drift' };

  // xong hoặc xong 3
  const xongMatch = lower.match(/^(?:\/)?(?:xong|done)(?:\s+#?(\d+))?$/);
  if (xongMatch) {
    return { cmd: 'xong', rowNum: xongMatch[1] ? parseInt(xongMatch[1], 10) : null };
  }

  // be <lý do> (bể lịch / vỡ lịch thủ công)
  const beMatch = text.match(/^(?:\/)?(?:be|bể|vo\s+lich|vỡ\s+lịch)(?:\s+(.+))?$/i);
  if (beMatch) {
    return { cmd: 'be', reason: String(beMatch[1] || 'Vỡ lịch đột xuất').trim() };
  }

  // san hoặc san 15 (thu gọn block thói quen về mức sàn)
  const sanMatch = lower.match(/^(?:\/)?(?:san|sàn)(?:\s+(\d+))?$/);
  if (sanMatch) {
    return { cmd: 'san', minutes: sanMatch[1] ? parseInt(sanMatch[1], 10) : null };
  }

  // doi 14h-16h hoặc doi 14:00-16:30 hoặc ket 14h-16h
  const doiMatch = text.match(/^(?:\/)?(?:doi|dời|ket|kẹt)\s+(\d{1,2}(?:[:h]\d{0,2})?)\s*[-–to]+\s*(\d{1,2}(?:[:h]\d{0,2})?)(?:\s+(.+))?$/i);
  if (doiMatch) {
    const sMin = parseTimeTokenToMinutes_(doiMatch[1]);
    const eMin = parseTimeTokenToMinutes_(doiMatch[2]);
    if (sMin >= 0 && eMin > sMin) {
      return {
        cmd: 'doi',
        startMin: sMin,
        endMin: eMin,
        reason: String(doiMatch[3] || 'Kẹt việc đột xuất').trim()
      };
    }
  }

  // Hỗ trợ tiền tố "mai " để lên việc cho ngày mai: "mai q1 ..." hoặc "mai hl ..."
  let dateOffset = 0;
  let taskText = text;
  const maiPrefix = taskText.match(/^(?:\/)?(?:mai|tomorrow)\s+(.+)$/i);
  if (maiPrefix) {
    dateOffset = 1;
    taskText = maiPrefix[1].trim();
  }

  // hl <tiêu đề> [@khối] — Highlight (mặc định Q1)
  const hlMatch = taskText.match(/^(?:\/)?(?:hl|highlight|mit)\s+(.+)$/i);
  if (hlMatch) {
    const parts = extractTargetBlock_(hlMatch[1]);
    return {
      cmd: 'task',
      quadrant: 'Q1',
      isHighlight: true,
      title: parts.cleanTitle,
      targetBlock: parts.targetBlock,
      dateOffset: dateOffset,
      via: 'Rule'
    };
  }

  // q1 / q2 / q3 / q4 <tiêu đề> [@khối]
  const qMatch = taskText.match(/^(?:\/)?(q[1-4])\s+(.+)$/i);
  if (qMatch) {
    const parts = extractTargetBlock_(qMatch[2]);
    return {
      cmd: 'task',
      quadrant: qMatch[1].toUpperCase(),
      isHighlight: false,
      title: parts.cleanTitle,
      targetBlock: parts.targetBlock,
      dateOffset: dateOffset,
      via: 'Rule'
    };
  }

  // Câu tự nhiên không có tiền tố -> thử Tầng 2 (AI) nếu có key, không thì mặc định Q2
  return { cmd: 'natural', rawText: taskText, dateOffset: dateOffset };
}

function callCalendarLLM_(rawText) {
  const secrets = getCalSecrets_();
  if (!secrets.llmApiKey) return null;

  const prompt = [
    'Phân loại câu việc cần làm tiếng Việt vào Ma trận Eisenhower thành JSON đúng 4 khóa:',
    '{"quadrant":"Q1|Q2|Q3|Q4","isHighlight":false,"title":"tên việc ngắn gọn","targetBlock":"tên khối lớn nếu nhắc tới như đi làm/học, không thì rỗng"}',
    'Quy tắc: Q1=Quan trọng+Gấp; Q2=Quan trọng+Chưa gấp; Q3=Gấp+Không quan trọng (mail, hành chính); Q4=Không quan trọng.',
    'Câu gốc: ' + rawText
  ].join('\n');

  const url =
    'https://generativelanguage.googleapis.com/v1beta/models/' +
    encodeURIComponent(secrets.llmModel) +
    ':generateContent?key=' +
    encodeURIComponent(secrets.llmApiKey);

  try {
    const res = UrlFetchApp.fetch(url, {
      method: 'post',
      contentType: 'application/json',
      payload: JSON.stringify({
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: { temperature: 0.1, responseMimeType: 'application/json' }
      }),
      muteHttpExceptions: true
    });
    if (res.getResponseCode() < 200 || res.getResponseCode() >= 300) return null;
    const json = JSON.parse(res.getContentText());
    const txt = json && json.candidates && json.candidates[0] && json.candidates[0].content &&
      json.candidates[0].content.parts && json.candidates[0].content.parts[0] &&
      json.candidates[0].content.parts[0].text;
    if (!txt) return null;
    const obj = JSON.parse(String(txt).replace(/^```json\s*/i, '').replace(/```$/, '').trim());
    if (obj && ['Q1', 'Q2', 'Q3', 'Q4'].indexOf(obj.quadrant) !== -1 && obj.title) {
      return {
        cmd: 'task',
        quadrant: obj.quadrant,
        isHighlight: Boolean(obj.isHighlight),
        title: String(obj.title).trim(),
        targetBlock: String(obj.targetBlock || '').trim(),
        via: 'AI'
      };
    }
  } catch (e) {
    Logger.log('callCalendarLLM_ error: ' + e);
  }
  return null;
}

function resolveCalendarInput_(rawText) {
  const parsed = parseCalendarCommand_(rawText);
  if (!parsed) return null;
  if (parsed.cmd !== 'natural') return parsed;

  const aiRes = callCalendarLLM_(parsed.rawText);
  if (aiRes) {
    aiRes.dateOffset = parsed.dateOffset || 0;
    return aiRes;
  }

  const parts = extractTargetBlock_(parsed.rawText);
  return {
    cmd: 'task',
    quadrant: 'Q2',
    isHighlight: false,
    title: parts.cleanTitle,
    targetBlock: parts.targetBlock,
    dateOffset: parsed.dateOffset || 0,
    via: 'Fallback'
  };
}

// ==================== CalendarSync.gs ====================
/**
 * CalendarSync.gs — Lõi thao tác Google Calendar an toàn:
 *  1) Chèn checklist Eisenhower Q1–Q3 + Highlight vào description khối lớn (giữ nguyên ghi chú gốc ngoài marker)
 *  2) cloneWeekClean_(): Nhân bản tuần sau LUÔN đặt description = "" + chống trùng + bỏ qua Important/Classroom
 *  3) healSchedule_() & shrinkToFloor_(): Tự dời block vào khe trống, CẤM TUYỆT ĐỐI sửa Important/Classroom
 */

const COACH_START_MARKER_ = '--- [Calendar Coach] ---';
const COACH_END_MARKER_ = '--- [/Calendar Coach] ---';

function buildCoachChecklistText_(tasks) {
  const active = (tasks || []).filter(t => t.quadrant !== 'Q4' && t.status !== 'Dropped');
  if (!active.length) return '';

  const lines = [COACH_START_MARKER_];
  const highlights = active.filter(t => t.isHighlight);
  const q1 = active.filter(t => !t.isHighlight && t.quadrant === 'Q1');
  const q2 = active.filter(t => !t.isHighlight && t.quadrant === 'Q2');
  const q3 = active.filter(t => !t.isHighlight && t.quadrant === 'Q3');

  function fmtRow(t, icon) {
    const check = t.status === 'Done' ? '✅' : icon;
    return check + ' ' + t.title + (t.status === 'Done' ? ' (xong)' : '');
  }

  highlights.forEach(t => lines.push((t.status === 'Done' ? '✅' : '⭐') + ' HIGHLIGHT: ' + t.title));
  q1.forEach(t => lines.push(fmtRow(t, '🔥 [Q1]')));
  q2.forEach(t => lines.push(fmtRow(t, '🎯 [Q2]')));
  q3.forEach(t => lines.push(fmtRow(t, '⚡ [Q3]')));
  lines.push(COACH_END_MARKER_);
  return lines.join('\n');
}

/**
 * Bảo toàn 100% ghi chú gốc / link họp Google Meet ngoài cặp marker [Calendar Coach].
 */
function mergeCoachChecklist_(existingDesc, tasks) {
  const raw = String(existingDesc || '');
  const re = new RegExp(
    '\\n?' + COACH_START_MARKER_.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') +
    '[\\s\\S]*?' + COACH_END_MARKER_.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\n?',
    'g'
  );
  const base = raw.replace(re, '').trim();
  const block = buildCoachChecklistText_(tasks);
  if (!block) return base;
  return base ? (block + '\n\n' + base) : block;
}

function getDayBounds_(dateStr, tz) {
  const now = new Date();
  const rawOffset = Utilities.formatDate(now, tz, 'Z');
  const isoOffset = rawOffset.replace(/^([+-]\d{2})(\d{2})$/, '$1:$2');
  return {
    start: new Date(dateStr + 'T00:00:00' + isoOffset),
    end: new Date(dateStr + 'T23:59:59' + isoOffset)
  };
}

function findTargetMacroEvent_(dateStr, targetHint, cfg) {
  const bounds = getDayBounds_(dateStr, cfg.TIMEZONE);
  const cals = CalendarApp.getAllCalendars();
  const candidates = [];
  const hint = String(targetHint || '').trim().toLowerCase();

  for (let i = 0; i < cals.length; i++) {
    const cal = cals[i];
    if (!isEditableCalendar_(cal.getName(), cal.getId(), cfg)) continue;
    const events = cal.getEvents(bounds.start, bounds.end);
    for (let j = 0; j < events.length; j++) {
      const ev = events[j];
      if (ev.isAllDayEvent()) continue;
      const title = String(ev.getTitle() || '');
      if (title.indexOf('[Task] ') === 0) continue;
      const durMin = Math.round((ev.getEndTime().getTime() - ev.getStartTime().getTime()) / 60000);
      candidates.push({ ev, title, durMin, calName: cal.getName() });
    }
  }
  if (!candidates.length) return null;

  if (hint) {
    const matched = candidates.find(c => c.title.toLowerCase().indexOf(hint) !== -1);
    if (matched) return matched;
  }
  // Mặc định ưu tiên khối lớn nhất trong ngày (vd: "Đi làm" 8h–17h)
  candidates.sort((a, b) => b.durMin - a.durMin);
  return candidates[0];
}

function syncEventChecklistFromSheet_(eventObj, dateStr, targetBlockName, cfg) {
  if (!eventObj) return false;
  const sheet = getCalSpreadsheet_().getSheetByName('Tasks_Eisenhower');
  if (!sheet) return false;
  const rows = sheet.getDataRange().getValues();
  const evId = eventObj.getId();
  const tasks = [];

  for (let i = 1; i < rows.length; i++) {
    const rawDate = rows[i][1];
    const dStr = Object.prototype.toString.call(rawDate) === '[object Date]'
      ? Utilities.formatDate(rawDate, cfg.TIMEZONE, 'yyyy-MM-dd')
      : String(rawDate || '').slice(0, 10);
    if (dStr !== dateStr) continue;
    const rowEvId = String(rows[i][7] || '').trim();
    const rowBlock = String(rows[i][5] || '').trim().toLowerCase();
    if (rowEvId !== evId && (!targetBlockName || rowBlock !== targetBlockName.toLowerCase())) continue;

    tasks.push({
      quadrant: String(rows[i][2] || 'Q2').trim(),
      isHighlight: String(rows[i][3] || '').toUpperCase() === 'YES',
      title: String(rows[i][4] || '').trim(),
      status: String(rows[i][6] || 'Todo').trim()
    });
  }

  const nextDesc = mergeCoachChecklist_(eventObj.getDescription(), tasks);
  eventObj.setDescription(nextDesc);
  return true;
}

/**
 * Nhân bản lịch tuần hiện tại (Thứ 2 -> Chủ nhật) sang tuần sau (+7 ngày):
 * - LUÔN đặt description = "" (xóa sạch ghi chú cũ)
 * - Bỏ qua tuyệt đối LOCKED_CALENDARS (Important / Classroom) & sự kiện [Task]
 * - Chống tạo trùng theo (calId + title + startTime)
 */
function cloneWeekClean_(cfg) {
  const tz = cfg.TIMEZONE;
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const dow = parseInt(Utilities.formatDate(now, tz, 'u'), 10); // 1=Mon..7=Sun
  const boundsToday = getDayBounds_(todayStr, tz);
  const monStart = new Date(boundsToday.start.getTime() - (dow - 1) * 86400000);
  const sunEnd = new Date(monStart.getTime() + 7 * 86400000 - 1000);
  const nextMonStart = new Date(monStart.getTime() + 7 * 86400000);
  const nextSunEnd = new Date(sunEnd.getTime() + 7 * 86400000);

  const cals = CalendarApp.getAllCalendars();
  let created = 0;
  let skippedDup = 0;
  let skippedLocked = 0;

  for (let i = 0; i < cals.length; i++) {
    const cal = cals[i];
    if (isLockedCalendar_(cal.getName(), cal.getId(), cfg)) {
      skippedLocked++;
      continue;
    }
    if (!isEditableCalendar_(cal.getName(), cal.getId(), cfg)) continue;

    const existingNext = cal.getEvents(nextMonStart, nextSunEnd);
    const dupSet = {};
    existingNext.forEach(ev => {
      dupSet[ev.getTitle() + '|' + ev.getStartTime().getTime()] = true;
    });

    const curEvents = cal.getEvents(monStart, sunEnd);
    for (let j = 0; j < curEvents.length; j++) {
      const ev = curEvents[j];
      const title = String(ev.getTitle() || '');
      const desc = String(ev.getDescription() || '');
      if (title.indexOf('[Task] ') === 0 || desc.indexOf('Work_Brain_Hub') !== -1) continue;

      const newStart = new Date(ev.getStartTime().getTime() + 7 * 86400000);
      const newEnd = new Date(ev.getEndTime().getTime() + 7 * 86400000);
      const key = title + '|' + newStart.getTime();
      if (dupSet[key]) {
        skippedDup++;
        continue;
      }

      if (ev.isAllDayEvent()) {
        cal.createAllDayEvent(title, newStart, { description: '', location: ev.getLocation() || '' });
      } else {
        cal.createEvent(title, newStart, newEnd, { description: '', location: ev.getLocation() || '' });
      }
      dupSet[key] = true;
      created++;
    }
  }

  return {
    created,
    skippedDup,
    skippedLocked,
    nextWeekLabel: Utilities.formatDate(nextMonStart, tz, 'dd/MM') + '–' + Utilities.formatDate(nextSunEnd, tz, 'dd/MM')
  };
}

/**
 * Tìm khe trống gần nhất trong ngày sau minAfter (trước 22:00) không đè lên BẤT KỲ lịch nào
 * (bao gồm cả Important & Classroom).
 */
function findFreeSlotMinutes_(busyIntervals, durationMin, minAfter) {
  const sorted = busyIntervals.slice().sort((a, b) => a.start - b.start);
  let cursor = Math.max(minAfter, 7 * 60);
  const dayLimit = 22 * 60;

  for (let i = 0; i < sorted.length; i++) {
    const b = sorted[i];
    if (b.end <= cursor) continue;
    if (b.start - cursor >= durationMin) {
      return { start: cursor, end: cursor + durationMin };
    }
    cursor = Math.max(cursor, b.end);
  }
  if (dayLimit - cursor >= durationMin) {
    return { start: cursor, end: cursor + durationMin };
  }
  return null;
}

function logDriftRow_(dateStr, weekday, origSlot, title, action, newSlot, reason) {
  const sheet = getCalSpreadsheet_().getSheetByName('DriftLog');
  if (!sheet) return;
  sheet.appendRow([dateStr, weekday, origSlot, title, action, newSlot || '', reason || '']);
}

function healSchedule_(startMin, endMin, reason, cfg) {
  const tz = cfg.TIMEZONE;
  const now = new Date();
  const dateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const weekday = Utilities.formatDate(now, tz, 'EEE');
  const bounds = getDayBounds_(dateStr, tz);
  const cals = CalendarApp.getAllCalendars();

  const busy = [{ start: startMin, end: endMin }];
  const toMove = [];

  for (let i = 0; i < cals.length; i++) {
    const cal = cals[i];
    const locked = isLockedCalendar_(cal.getName(), cal.getId(), cfg);
    const editable = isEditableCalendar_(cal.getName(), cal.getId(), cfg);
    if (!locked && !editable) continue;

    const events = cal.getEvents(bounds.start, bounds.end);
    for (let j = 0; j < events.length; j++) {
      const ev = events[j];
      if (ev.isAllDayEvent()) continue;
      const sM = Math.round((ev.getStartTime().getTime() - bounds.start.getTime()) / 60000);
      const eM = Math.round((ev.getEndTime().getTime() - bounds.start.getTime()) / 60000);
      const overlaps = sM < endMin && eM > startMin;
      if (overlaps && editable && !locked) {
        toMove.push({ ev, title: ev.getTitle(), start: sM, end: eM, dur: eM - sM });
      } else {
        busy.push({ start: sM, end: eM });
      }
    }
  }

  const moved = [];
  const unmovable = [];
  toMove.forEach(item => {
    const slot = findFreeSlotMinutes_(busy, item.dur, endMin);
    const origLabel = formatMinutesHHMM_(item.start) + '–' + formatMinutesHHMM_(item.end);
    if (!slot) {
      unmovable.push(item.title + ' (' + origLabel + ')');
      logDriftRow_(dateStr, weekday, origLabel, item.title, 'Skipped', '', reason);
      return;
    }
    const ns = new Date(bounds.start.getTime() + slot.start * 60000);
    const ne = new Date(bounds.start.getTime() + slot.end * 60000);
    item.ev.setTime(ns, ne);
    busy.push(slot);
    const newLabel = formatMinutesHHMM_(slot.start) + '–' + formatMinutesHHMM_(slot.end);
    moved.push({ title: item.title, from: origLabel, to: newLabel });
    logDriftRow_(dateStr, weekday, origLabel, item.title, 'Moved', newLabel, reason);
  });

  return { moved, unmovable };
}

function shrinkNextBlockToFloor_(floorMin, cfg) {
  const tz = cfg.TIMEZONE;
  const now = new Date();
  const dateStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const weekday = Utilities.formatDate(now, tz, 'EEE');
  const bounds = getDayBounds_(dateStr, tz);
  const minDur = floorMin || cfg.MIN_FLOOR_MINUTES || 15;
  const cals = CalendarApp.getAllCalendars();
  let best = null;

  for (let i = 0; i < cals.length; i++) {
    const cal = cals[i];
    if (!isEditableCalendar_(cal.getName(), cal.getId(), cfg)) continue;
    const events = cal.getEvents(now, bounds.end);
    for (let j = 0; j < events.length; j++) {
      const ev = events[j];
      if (ev.isAllDayEvent()) continue;
      const dur = Math.round((ev.getEndTime().getTime() - ev.getStartTime().getTime()) / 60000);
      if (dur <= minDur) continue;
      if (!best || ev.getStartTime().getTime() < best.ev.getStartTime().getTime()) {
        best = { ev, title: ev.getTitle(), start: ev.getStartTime(), end: ev.getEndTime() };
      }
    }
  }

  if (!best) return null;
  const origLabel = Utilities.formatDate(best.start, tz, 'HH:mm') + '–' + Utilities.formatDate(best.end, tz, 'HH:mm');
  const newEnd = new Date(best.start.getTime() + minDur * 60000);
  best.ev.setTime(best.start, newEnd);
  const newLabel = Utilities.formatDate(best.start, tz, 'HH:mm') + '–' + Utilities.formatDate(newEnd, tz, 'HH:mm');
  logDriftRow_(dateStr, weekday, origLabel, best.title, 'Shrunk', newLabel, 'Thu về mức sàn ' + minDur + 'p');
  return { title: best.title, from: origLabel, to: newLabel, minutes: minDur };
}

// ==================== CalendarBot.gs ====================
/**
 * CalendarBot.gs — Bot Telegram thứ 3 độc lập cho Lịch Tuần 2 Tầng
 * (Macro Calendar Blocks + Eisenhower Q1–Q4 + Clone sạch + Chữa lành lịch + Drift Log)
 */

function escapeCalHtml_(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function sendCalTelegram_(text, parseMode, overrideChatId) {
  const secrets = getCalSecrets_();
  const chatId = overrideChatId || secrets.chatId;
  if (!secrets.botToken || !chatId) return;

  const url = 'https://api.telegram.org/bot' + secrets.botToken + '/sendMessage';
  const body = {
    chat_id: chatId,
    text: String(text || ''),
    disable_web_page_preview: true
  };
  if (parseMode) body.parse_mode = parseMode;

  UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(body),
    muteHttpExceptions: true
  });
}

function countTodayQ12Todo_(dateStr, tz) {
  const sheet = getCalSpreadsheet_().getSheetByName('Tasks_Eisenhower');
  if (!sheet) return 0;
  const rows = sheet.getDataRange().getValues();
  let cnt = 0;
  for (let i = 1; i < rows.length; i++) {
    const rawDate = rows[i][1];
    const dStr = Object.prototype.toString.call(rawDate) === '[object Date]'
      ? Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd')
      : String(rawDate || '').slice(0, 10);
    if (dStr !== dateStr) continue;
    const q = String(rows[i][2] || '').trim();
    const st = String(rows[i][6] || 'Todo').trim();
    if ((q === 'Q1' || q === 'Q2') && st === 'Todo') cnt++;
  }
  return cnt;
}

function buildDaySummary_(dateStr, label, onlyTodo, cfg) {
  const sheet = getCalSpreadsheet_().getSheetByName('Tasks_Eisenhower');
  const lines = ['📅 <b>' + label + ' (' + dateStr + ')</b>'];
  let count = 0;

  if (sheet) {
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const rawDate = rows[i][1];
      const dStr = Object.prototype.toString.call(rawDate) === '[object Date]'
        ? Utilities.formatDate(rawDate, cfg.TIMEZONE, 'yyyy-MM-dd')
        : String(rawDate || '').slice(0, 10);
      if (dStr !== dateStr) continue;
      const q = String(rows[i][2] || 'Q2').trim();
      const hl = String(rows[i][3] || '').toUpperCase() === 'YES';
      const title = String(rows[i][4] || '').trim();
      const block = String(rows[i][5] || '').trim();
      const status = String(rows[i][6] || 'Todo').trim();
      if (onlyTodo && status !== 'Todo') continue;
      const icon = status === 'Done' ? '✅' : (hl ? '⭐' : (q === 'Q1' ? '🔥' : q === 'Q2' ? '🎯' : q === 'Q3' ? '⚡' : '🗑'));
      const blkTag = block ? ' <i>(@' + escapeCalHtml_(block) + ')</i>' : '';
      lines.push(icon + ' <b>#' + (i + 1) + '</b> [' + q + '] ' + escapeCalHtml_(title) + blkTag);
      count++;
    }
  }

  if (!count) {
    lines.push(onlyTodo ? '🎉 Không còn việc nào chưa làm!' : 'Chưa có việc nào. Thử nhắn: <code>hl Báo cáo tuần @đi làm</code>');
  } else {
    lines.push('\n<i>Gõ "xong &lt;số&gt;" (hoặc "xong" để đóng Highlight).</i>');
  }
  return lines.join('\n');
}

function buildTodaySummary_(cfg) {
  const today = Utilities.formatDate(new Date(), cfg.TIMEZONE, 'yyyy-MM-dd');
  return buildDaySummary_(today, 'EISENHOWER HÔM NAY', false, cfg);
}

function buildPendingSummary_(cfg) {
  const today = Utilities.formatDate(new Date(), cfg.TIMEZONE, 'yyyy-MM-dd');
  return buildDaySummary_(today, 'VIỆC CHƯA XONG HÔM NAY', true, cfg);
}

function buildTomorrowSummary_(cfg) {
  const tom = new Date(Date.now() + 86400000);
  const tomStr = Utilities.formatDate(tom, cfg.TIMEZONE, 'yyyy-MM-dd');
  return buildDaySummary_(tomStr, 'KẾ HOẠCH NGÀY MAI', false, cfg);
}

function markEisenhowerDone_(rowNum, cfg) {
  const sheet = getCalSpreadsheet_().getSheetByName('Tasks_Eisenhower');
  if (!sheet) return '⚠️ Không thấy tab Tasks_Eisenhower.';
  const today = Utilities.formatDate(new Date(), cfg.TIMEZONE, 'yyyy-MM-dd');
  const rows = sheet.getDataRange().getValues();

  let targetRow = rowNum;
  if (!targetRow) {
    // Mặc định tìm Highlight đang Todo hôm nay, hoặc việc Q1/Q2 Todo đầu tiên hôm nay
    for (let i = 1; i < rows.length; i++) {
      const dStr = Object.prototype.toString.call(rows[i][1]) === '[object Date]'
        ? Utilities.formatDate(rows[i][1], cfg.TIMEZONE, 'yyyy-MM-dd')
        : String(rows[i][1] || '').slice(0, 10);
      if (dStr === today && String(rows[i][3] || '').toUpperCase() === 'YES' && String(rows[i][6] || '') === 'Todo') {
        targetRow = i + 1;
        break;
      }
    }
  }
  if (!targetRow || targetRow < 2 || targetRow > rows.length) {
    return '⚠️ Không tìm thấy việc để đánh dấu xong. Gõ <code>today</code> để xem số dòng.';
  }

  const row = rows[targetRow - 1];
  const title = String(row[4] || '').trim();
  const blockName = String(row[5] || '').trim();
  const evId = String(row[7] || '').trim();
  sheet.getRange(targetRow, 7).setValue('Done');

  // Đồng bộ lại dấu ✅ trong description của khối Calendar
  if (evId) {
    try {
      const cals = CalendarApp.getAllCalendars();
      for (let i = 0; i < cals.length; i++) {
        if (!isEditableCalendar_(cals[i].getName(), cals[i].getId(), cfg)) continue;
        const ev = cals[i].getEventById(evId);
        if (ev) {
          syncEventChecklistFromSheet_(ev, today, blockName, cfg);
          break;
        }
      }
    } catch (e) {
      Logger.log('markEisenhowerDone_ cal sync error: ' + e);
    }
  }
  return '✅ Đã hoàn thành <b>#' + targetRow + '</b>: ' + escapeCalHtml_(title);
}

function buildDriftReport_(cfg) {
  const tz = cfg.TIMEZONE;
  const now = new Date();
  const fromStr = Utilities.formatDate(new Date(now.getTime() - 6 * 86400000), tz, 'yyyy-MM-dd');

  const tkSheet = getCalSpreadsheet_().getSheetByName('Tasks_Eisenhower');
  let hlTotal = 0, hlDone = 0, q12Done = 0;
  if (tkSheet) {
    const rows = tkSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const dStr = Object.prototype.toString.call(rows[i][1]) === '[object Date]'
        ? Utilities.formatDate(rows[i][1], tz, 'yyyy-MM-dd')
        : String(rows[i][1] || '').slice(0, 10);
      if (dStr < fromStr) continue;
      const q = String(rows[i][2] || '').trim();
      const hl = String(rows[i][3] || '').toUpperCase() === 'YES';
      const done = String(rows[i][6] || '').trim() === 'Done';
      if (hl) { hlTotal++; if (done) hlDone++; }
      if ((q === 'Q1' || q === 'Q2') && done) q12Done++;
    }
  }

  const drSheet = getCalSpreadsheet_().getSheetByName('DriftLog');
  let driftCnt = 0;
  const slotMap = {};
  if (drSheet) {
    const rows = drSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      const dStr = Object.prototype.toString.call(rows[i][0]) === '[object Date]'
        ? Utilities.formatDate(rows[i][0], tz, 'yyyy-MM-dd')
        : String(rows[i][0] || '').slice(0, 10);
      if (dStr < fromStr) continue;
      driftCnt++;
      const slot = String(rows[i][2] || 'Khác').trim();
      slotMap[slot] = (slotMap[slot] || 0) + 1;
    }
  }

  const topSlot = Object.keys(slotMap).sort((a, b) => slotMap[b] - slotMap[a])[0] || '';
  const hlPct = hlTotal > 0 ? Math.round((hlDone / hlTotal) * 100) : 0;

  const lines = [
    '📊 <b>BÁO CÁO DRIFT &amp; HIỆU SUẤT (7 NGÀY)</b>',
    '• Highlight hoàn thành: <b>' + hlDone + '/' + hlTotal + '</b> (' + hlPct + '%)',
    '• Việc Q1 + Q2 đã xong: <b>' + q12Done + '</b>',
    '• Số lần vỡ/dời lịch: <b>' + driftCnt + '</b>'
  ];
  if (topSlot) {
    lines.push('• ⚠️ Khung hay vỡ nhất: <b>' + escapeCalHtml_(topSlot) + '</b> (' + slotMap[topSlot] + ' lần)');
    lines.push('<i>Gợi ý: thử chuyển block Sâu khỏi khung ' + escapeCalHtml_(topSlot) + ' trong lich-mau-tuan.md.</i>');
  }
  return lines.join('\n');
}

function sendEveningCheck() {
  const cfg = getCalConfig_();
  const msg =
    '🌙 <b>SHUT-DOWN RITUAL (21:00)</b>\n' +
    buildTodaySummary_(cfg) +
    '\n\n<i>30 giây chốt ngày: gõ "xong &lt;số&gt;" cho việc đã xong, hoặc "be &lt;lý do&gt;" nếu hôm nay bị vỡ lịch.</i>';
  sendCalTelegram_(msg, 'HTML');
}

function handleCalUpdate_(update) {
  const msg = update && (update.message || update.edited_message);
  if (!msg || !msg.text || !msg.chat) return;

  const secrets = getCalSecrets_();
  const chatId = String(msg.chat.id);
  if (!secrets.chatId || chatId !== secrets.chatId) return;

  const cfg = getCalConfig_();
  const text = String(msg.text).trim();
  const parsed = resolveCalendarInput_(text);
  if (!parsed) return;

  if (parsed.cmd === 'help') {
    sendCalTelegram_(
      [
        '🗓 <b>Calendar Coach Bot (2 Tầng)</b>',
        '• <code>hl Báo cáo tuần @đi làm</code> — chốt 1 Highlight hôm nay',
        '• <code>q1/q2/q3/q4 Tên việc @tên khối</code> — xếp Eisenhower &amp; chèn vào ghi chú khối Calendar',
        '• <code>today</code> · <code>con</code> (chưa xong) · <code>mai</code> (kế hoạch ngày mai)',
        '• <code>mai q1 Tên việc @đi làm</code> — lên việc trước cho ngày mai',
        '• <code>xong</code> hoặc <code>xong 3</code> — đánh dấu hoàn thành',
        '• <code>clone</code> — nhân bản lịch tuần sau (xóa sạch ghi chú cũ)',
        '• <code>doi 14h-16h</code> / <code>san</code> — chữa lành lịch khi kẹt (cấm đụng Important/Classroom)',
        '• <code>be &lt;lý do&gt;</code> · <code>drift</code> — ghi nhận &amp; xem báo cáo vỡ lịch 7 ngày'
      ].join('\n'),
      'HTML',
      chatId
    );
    return;
  }

  if (parsed.cmd === 'today') {
    sendCalTelegram_(buildTodaySummary_(cfg), 'HTML', chatId);
    return;
  }

  if (parsed.cmd === 'con') {
    sendCalTelegram_(buildPendingSummary_(cfg), 'HTML', chatId);
    return;
  }

  if (parsed.cmd === 'mai') {
    sendCalTelegram_(buildTomorrowSummary_(cfg), 'HTML', chatId);
    return;
  }

  if (parsed.cmd === 'xong') {
    sendCalTelegram_(markEisenhowerDone_(parsed.rowNum, cfg), 'HTML', chatId);
    return;
  }

  if (parsed.cmd === 'drift') {
    sendCalTelegram_(buildDriftReport_(cfg), 'HTML', chatId);
    return;
  }

  if (parsed.cmd === 'be') {
    const now = new Date();
    const dateStr = Utilities.formatDate(now, cfg.TIMEZONE, 'yyyy-MM-dd');
    const weekday = Utilities.formatDate(now, cfg.TIMEZONE, 'EEE');
    const slot = Utilities.formatDate(now, cfg.TIMEZONE, 'HH:00');
    logDriftRow_(dateStr, weekday, slot, 'Vỡ lịch chung', 'Broken', '', parsed.reason);
    sendCalTelegram_('📝 Đã ghi nhận vào <b>DriftLog</b> (' + slot + '): <i>' + escapeCalHtml_(parsed.reason) + '</i>', 'HTML', chatId);
    return;
  }

  if (parsed.cmd === 'clone') {
    const res = cloneWeekClean_(cfg);
    sendCalTelegram_(
      '✅ <b>Đã nhân bản lịch tuần sau (' + res.nextWeekLabel + ')</b>\n' +
      '• Tạo mới: <b>' + res.created + '</b> block <i>(ghi chú cũ đã xóa sạch 100%)</i>\n' +
      '• Bỏ qua trùng: ' + res.skippedDup + ' · Bỏ qua lịch khóa (Important/Classroom): ' + res.skippedLocked,
      'HTML',
      chatId
    );
    return;
  }

  if (parsed.cmd === 'doi') {
    const res = healSchedule_(parsed.startMin, parsed.endMin, parsed.reason, cfg);
    if (!res.moved.length && !res.unmovable.length) {
      sendCalTelegram_('👌 Không có block nào (thuộc lịch được phép sửa) bị đè trong khung ' + formatMinutesHHMM_(parsed.startMin) + '–' + formatMinutesHHMM_(parsed.endMin) + '.', null, chatId);
      return;
    }
    const lines = ['🩹 <b>Đã chữa lành lịch hôm nay:</b>'];
    res.moved.forEach(m => lines.push('• Dời <b>' + escapeCalHtml_(m.title) + '</b>: ' + m.from + ' → <b>' + m.to + '</b>'));
    res.unmovable.forEach(u => lines.push('• ⚠️ Hết khe trống hôm nay: ' + escapeCalHtml_(u)));
    sendCalTelegram_(lines.join('\n'), 'HTML', chatId);
    return;
  }

  if (parsed.cmd === 'san') {
    const res = shrinkNextBlockToFloor_(parsed.minutes, cfg);
    if (!res) {
      sendCalTelegram_('👌 Không còn block nào sắp tới hôm nay để thu về mức sàn.', null, chatId);
      return;
    }
    sendCalTelegram_(
      '⏱ Đã thu <b>' + escapeCalHtml_(res.title) + '</b> về mức sàn <b>' + res.minutes + ' phút</b> (' + res.from + ' → <b>' + res.to + '</b>) để không đứt mạch!',
      'HTML',
      chatId
    );
    return;
  }

  // Thêm việc Eisenhower Q1–Q4 / Highlight + tự chèn vào description khối Calendar lớn
  if (parsed.cmd === 'task') {
    const now = new Date();
    const offsetDays = parsed.dateOffset || 0;
    const targetDateObj = new Date(now.getTime() + offsetDays * 86400000);
    const targetDateStr = Utilities.formatDate(targetDateObj, cfg.TIMEZONE, 'yyyy-MM-dd');
    const dayLabel = offsetDays === 1 ? 'Ngày mai (' + targetDateStr + ')' : 'Hôm nay';
    const sheet = getCalSpreadsheet_().getSheetByName('Tasks_Eisenhower');
    if (!sheet) {
      sendCalTelegram_('⚠️ Chưa có tab Tasks_Eisenhower. Hãy chạy hàm initCalendarSheet() trong Apps Script.', null, chatId);
      return;
    }

    let calEv = null;
    let blockTitle = parsed.targetBlock || '';
    if (parsed.quadrant !== 'Q4') {
      const found = findTargetMacroEvent_(targetDateStr, parsed.targetBlock, cfg);
      if (found) {
        calEv = found.ev;
        blockTitle = found.title;
      }
    }

    const taskId = 'cc-' + Utilities.formatDate(now, cfg.TIMEZONE, 'yyyyMMddHHmmss');
    sheet.appendRow([
      taskId,
      targetDateStr,
      parsed.quadrant,
      parsed.isHighlight ? 'YES' : 'NO',
      parsed.title,
      blockTitle,
      parsed.quadrant === 'Q4' ? 'Dropped' : 'Todo',
      calEv ? calEv.getId() : '',
      'Telegram'
    ]);
    const rowNum = sheet.getLastRow();

    if (calEv) {
      syncEventChecklistFromSheet_(calEv, targetDateStr, blockTitle, cfg);
    }

    const q12Count = countTodayQ12Todo_(targetDateStr, cfg.TIMEZONE);
    const wipWarn = (q12Count > cfg.WIP_LIMIT_Q12)
      ? '\n⚠️ <b>Cảnh báo WIP:</b> ' + dayLabel + ' đã có <b>' + q12Count + '</b> việc Q1+Q2 (giới hạn khuyến nghị ≤ ' + cfg.WIP_LIMIT_Q12 + '). Cân nhắc đẩy bớt sang Q4/ngày khác!'
      : '';
    const calLine = calEv
      ? '\n🗓 Đã ghim vào ghi chú khối (' + dayLabel + '): <b>' + escapeCalHtml_(blockTitle) + '</b>'
      : (parsed.quadrant === 'Q4' ? '\n🗑 Đưa vào Q4 (Danh sách KHÔNG làm — không nhét lên Calendar).' : '\nℹ️ Chưa tìm thấy khối Calendar phù hợp ngày ' + targetDateStr + ' (đã lưu vào Sheet).');
    const icon = parsed.isHighlight ? '⭐ HIGHLIGHT' : ('[' + parsed.quadrant + ']');
    const starter = parsed.isHighlight ? '\n⏱ <i>Mẹo 10 phút: mở đúng việc này lên và làm 10 phút đầu ngay khi vào ca!</i>' : '';

    sendCalTelegram_(
      icon + ' <b>#' + rowNum + '</b> ' + escapeCalHtml_(parsed.title) +
      ' <i>[' + parsed.via + ']</i>' + calLine + starter + wipWarn,
      'HTML',
      chatId
    );
  }
}

function pollCalendarTelegram() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(2000)) return;
  try {
    const secrets = getCalSecrets_();
    if (!secrets.botToken || !secrets.chatId) return;

    const props = PropertiesService.getScriptProperties();
    const lastId = parseInt(props.getProperty('LAST_CAL_UPDATE_ID') || '0', 10) || 0;
    let url = 'https://api.telegram.org/bot' + secrets.botToken + '/getUpdates?timeout=0&limit=10';
    if (lastId > 0) url += '&offset=' + (lastId + 1);

    const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
    if (res.getResponseCode() < 200 || res.getResponseCode() >= 300) return;

    const data = JSON.parse(res.getContentText());
    if (!data || !data.ok || !Array.isArray(data.result) || !data.result.length) return;

    for (let i = 0; i < data.result.length; i++) {
      const upd = data.result[i];
      if (upd.update_id !== undefined) {
        props.setProperty('LAST_CAL_UPDATE_ID', String(upd.update_id));
      }
      try {
        handleCalUpdate_(upd);
      } catch (innerErr) {
        Logger.log('handleCalUpdate_ error: ' + innerErr);
      }
    }
  } catch (err) {
    Logger.log('pollCalendarTelegram error: ' + err);
  } finally {
    lock.releaseLock();
  }
}

// ==================== WebApp.gs ====================
/**
 * WebApp.gs — Bảng Eisenhower 4 ô trực quan chạy ngay trong Apps Script (doGet)
 * Nhúng HTML trực tiếp trong Code.gs để người dùng CHỈ CẦN DÁN 1 FILE DUY NHẤT!
 *  - Lên kế hoạch từ tối hôm trước (mặc định chọn Ngày mai)
 *  - Gõ việc -> chọn Q1/Q2/Q3/Q4 -> chọn khối Calendar đích -> bấm Thêm (nhảy thẳng vào ô)
 *  - 1 chạm "Đẩy sang Calendar": lưu vào Tasks_Eisenhower + chèn checklist vào khối lớn
 *  - 1 chạm "Reset bảng": xóa sạch bảng nháp (KHÔNG xóa lịch sử đã lưu trong Sheet)
 *  - Khối "Hôm nay còn chưa xong": 1 chạm chuyển sang ngày mai hoặc đánh dấu Done
 */

function doGet() {
  return HtmlService.createHtmlOutput(buildPlannerHtml_())
    .setTitle('Eisenhower Planner — Weekly Calendar Hub')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}

function apiGetPlannerData(dateStr) {
  const cfg = getCalConfig_();
  const tz = cfg.TIMEZONE;
  const now = new Date();
  const todayStr = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  const targetDate = /^\d{4}-\d{2}-\d{2}$/.test(String(dateStr || ''))
    ? String(dateStr)
    : Utilities.formatDate(new Date(now.getTime() + 86400000), tz, 'yyyy-MM-dd');

  // Lấy danh sách khối Calendar lớn của targetDate (chỉ lịch được phép sửa)
  const blocks = [];
  try {
    const bounds = getDayBounds_(targetDate, tz);
    const cals = CalendarApp.getAllCalendars();
    for (let i = 0; i < cals.length; i++) {
      const cal = cals[i];
      if (!isEditableCalendar_(cal.getName(), cal.getId(), cfg)) continue;
      const events = cal.getEvents(bounds.start, bounds.end);
      for (let j = 0; j < events.length; j++) {
        const ev = events[j];
        if (ev.isAllDayEvent()) continue;
        const title = String(ev.getTitle() || '');
        if (title.indexOf('[Task] ') === 0) continue;
        blocks.push({
          id: ev.getId(),
          title: title,
          time: Utilities.formatDate(ev.getStartTime(), tz, 'HH:mm') + '–' + Utilities.formatDate(ev.getEndTime(), tz, 'HH:mm'),
          calName: cal.getName()
        });
      }
    }
    blocks.sort((a, b) => a.time.localeCompare(b.time));
  } catch (e) {
    Logger.log('apiGetPlannerData blocks error: ' + e);
  }

  // Lấy các việc hôm nay còn chưa xong (Todo) để chuyển nhanh sang ngày mai
  const pendingToday = [];
  try {
    const sheet = getCalSpreadsheet_().getSheetByName('Tasks_Eisenhower');
    if (sheet) {
      const rows = sheet.getDataRange().getValues();
      for (let i = 1; i < rows.length; i++) {
        const rawDate = rows[i][1];
        const dStr = Object.prototype.toString.call(rawDate) === '[object Date]'
          ? Utilities.formatDate(rawDate, tz, 'yyyy-MM-dd')
          : String(rawDate || '').slice(0, 10);
        if (dStr === todayStr && String(rows[i][6] || 'Todo').trim() === 'Todo') {
          pendingToday.push({
            rowNum: i + 1,
            quadrant: String(rows[i][2] || 'Q2').trim(),
            isHighlight: String(rows[i][3] || '').toUpperCase() === 'YES',
            title: String(rows[i][4] || '').trim(),
            targetBlock: String(rows[i][5] || '').trim()
          });
        }
      }
    }
  } catch (e) {
    Logger.log('apiGetPlannerData pending error: ' + e);
  }

  return {
    today: todayStr,
    targetDate: targetDate,
    wipLimit: cfg.WIP_LIMIT_Q12 || 4,
    blocks: blocks,
    pendingToday: pendingToday
  };
}

function apiMarkPendingDone(rowNum) {
  const cfg = getCalConfig_();
  return { ok: true, msg: markEisenhowerDone_(parseInt(rowNum, 10), cfg) };
}

function apiPushEisenhowerPlan(payload) {
  const cfg = getCalConfig_();
  const tz = cfg.TIMEZONE;
  const targetDate = String((payload && payload.targetDate) || '').trim();
  const items = (payload && Array.isArray(payload.items)) ? payload.items : [];

  if (!/^\d{4}-\d{2}-\d{2}$/.test(targetDate)) {
    throw new Error('Ngày đích không hợp lệ (YYYY-MM-DD).');
  }
  if (!items.length) {
    return { ok: false, msg: 'Bảng đang trống — hãy thêm ít nhất 1 việc trước khi đẩy!' };
  }

  const sheet = getCalSpreadsheet_().getSheetByName('Tasks_Eisenhower');
  if (!sheet) throw new Error('Chưa thấy tab Tasks_Eisenhower. Hãy chạy initCalendarSheet() trước.');

  const stamp = Utilities.formatDate(new Date(), tz, 'yyyyMMddHHmmss');
  const touchedEvents = {};
  let added = 0;

  items.forEach((it, idx) => {
    const title = String(it.title || '').trim();
    if (!title) return;
    const quadrant = ['Q1', 'Q2', 'Q3', 'Q4'].indexOf(it.quadrant) !== -1 ? it.quadrant : 'Q2';
    const isHighlight = Boolean(it.isHighlight);
    const blockHint = String(it.targetBlock || '').trim();

    let calEv = null;
    let blockTitle = blockHint;
    if (quadrant !== 'Q4') {
      const found = findTargetMacroEvent_(targetDate, blockHint, cfg);
      if (found) {
        calEv = found.ev;
        blockTitle = found.title;
        touchedEvents[calEv.getId()] = { ev: calEv, title: blockTitle };
      }
    }

    sheet.appendRow([
      'wb-' + stamp + '-' + (idx + 1),
      targetDate,
      quadrant,
      isHighlight ? 'YES' : 'NO',
      title,
      blockTitle,
      quadrant === 'Q4' ? 'Dropped' : 'Todo',
      calEv ? calEv.getId() : '',
      'WebApp'
    ]);
    added++;
  });

  // Đồng bộ checklist vào các khối Calendar bị ảnh hưởng (giữ nguyên link Meet gốc ngoài marker)
  const syncedBlocks = [];
  Object.keys(touchedEvents).forEach(evId => {
    const entry = touchedEvents[evId];
    syncEventChecklistFromSheet_(entry.ev, targetDate, entry.title, cfg);
    syncedBlocks.push(entry.title);
  });

  return {
    ok: true,
    added: added,
    targetDate: targetDate,
    syncedBlocks: syncedBlocks,
    msg: syncedBlocks.length
      ? '✅ Đã đẩy ' + added + ' việc ngày ' + targetDate + ' vào khối: ' + syncedBlocks.join(', ')
      : '✅ Đã lưu ' + added + ' việc ngày ' + targetDate + ' vào Sheet (không có khối Calendar khớp).'
  };
}

function buildPlannerHtml_() {
  return [
    '<!DOCTYPE html><html lang="vi"><head><meta charset="UTF-8" />',
    '<meta name="viewport" content="width=device-width, initial-scale=1.0" />',
    '<style>',
    ':root{--bg:#f6f8fb;--card:#fff;--muted:#64748b;--text:#0f172a;--border:#e2e8f0;--primary:#2563eb;--soft:#f1f5f9;--q1:#fef2f2;--q1b:#ef4444;--q2:#eff6ff;--q2b:#2563eb;--q3:#fffbeb;--q3b:#f59e0b;--q4:#f1f5f9;--q4b:#64748b;--green:#10b981;}',
    '[data-theme="dark"]{--bg:#0b1120;--card:#111827;--muted:#94a3b8;--text:#f8fafc;--border:#1f2937;--soft:#1e293b;--q1:rgba(239,68,68,.13);--q2:rgba(37,99,235,.15);--q3:rgba(245,158,11,.13);--q4:rgba(100,116,139,.18);}',
    '*{box-sizing:border-box}body{margin:0;font-family:system-ui,-apple-system,Segoe UI,Roboto,sans-serif;background:var(--bg);color:var(--text);line-height:1.4}',
    '.wrap{max-width:1040px;margin:0 auto;padding:18px 14px 48px}',
    '.top{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:10px;margin-bottom:14px}',
    '.brand{display:flex;align-items:center;gap:10px;font-weight:800;font-size:1.05rem}',
    '.logo{width:34px;height:34px;border-radius:10px;background:linear-gradient(135deg,#2563eb,#10b981);color:#fff;display:grid;place-items:center;font-size:.86rem}',
    '.bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center}',
    'button,input,select{font:inherit;font-size:.86rem;border-radius:10px;border:1px solid var(--border);background:var(--card);color:var(--text);padding:8px 11px}',
    'button{font-weight:600;cursor:pointer;display:inline-flex;align-items:center;gap:5px}button:hover{background:var(--soft)}',
    '.btn-p{background:var(--primary);border-color:var(--primary);color:#fff}.btn-p:hover{opacity:.92;background:var(--primary)}',
    '.btn-g{background:var(--green);border-color:var(--green);color:#fff}.btn-g:hover{opacity:.92;background:var(--green)}',
    '.btn-d{color:#ef4444}',
    '.card{background:var(--card);border:1px solid var(--border);border-radius:14px;padding:14px 16px;margin-bottom:14px;box-shadow:0 1px 4px rgba(15,23,42,.04)}',
    '.add-grid{display:grid;grid-template-columns:1.8fr 105px 1.1fr auto auto;gap:8px;align-items:center}',
    '.chk{display:inline-flex;align-items:center;gap:5px;font-size:.84rem;font-weight:600;white-space:nowrap;cursor:pointer;padding:0 4px}',
    '.chk input{width:auto;margin:0}',
    '.wip{font-size:.8rem;font-weight:700;padding:4px 10px;border-radius:999px;background:var(--soft);color:var(--muted)}',
    '.wip.warn{background:#fef3c7;color:#92400e}',
    '.matrix{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:12px;margin-bottom:14px}',
    '.quad{border-radius:14px;padding:13px;border:1.5px solid transparent;min-height:145px}',
    '.q1{background:var(--q1);border-color:var(--q1b)}.q2{background:var(--q2);border-color:var(--q2b)}.q3{background:var(--q3);border-color:var(--q3b)}.q4{background:var(--q4);border-color:var(--q4b)}',
    '.qh{display:flex;justify-content:space-between;align-items:center;font-weight:800;font-size:.9rem;margin-bottom:8px}',
    '.qs{font-size:.74rem;color:var(--muted);font-weight:600}',
    '.item{background:var(--card);border:1px solid var(--border);border-radius:10px;padding:8px 10px;margin-bottom:7px;display:flex;justify-content:space-between;align-items:center;gap:8px;font-size:.86rem}',
    '.item-meta{font-size:.74rem;color:var(--muted);margin-top:2px}',
    '.empty{font-size:.8rem;color:var(--muted);font-style:italic;padding:10px 2px}',
    '.pend-row{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:8px 0;border-bottom:1px solid var(--border);font-size:.86rem}.pend-row:last-child{border-bottom:0}',
    '.actions{display:flex;flex-wrap:wrap;gap:8px;justify-content:space-between;align-items:center}',
    '.toast{position:fixed;right:16px;bottom:16px;background:#0f172a;color:#fff;padding:10px 15px;border-radius:10px;font-size:.85rem;font-weight:600;opacity:0;pointer-events:none;transition:opacity .2s;z-index:99}.toast.show{opacity:1}',
    '@media(max-width:760px){.add-grid,.matrix{grid-template-columns:1fr}}',
    '</style></head><body><div class="wrap">',
    '<div class="top">',
    '<div class="brand"><span class="logo">E4</span><span>Eisenhower Planner</span></div>',
    '<div class="bar">',
    '<label style="font-size:.8rem;color:var(--muted);font-weight:600">Ngày lập:</label>',
    '<input type="date" id="targetDate" />',
    '<span class="wip" id="wipBadge">Q1+Q2: 0/4</span>',
    '<button id="btnTheme" title="Sáng / Tối">◐</button>',
    '</div></div>',
    '<div class="card">',
    '<form id="addForm" class="add-grid">',
    '<input id="inTitle" placeholder="Nhập việc cho ngày mai..." required />',
    '<select id="inQuad"><option value="Q1">🔥 Q1 (Gấp+QT)</option><option value="Q2">🎯 Q2 (QT)</option><option value="Q3">⚡ Q3 (Gấp)</option><option value="Q4">🗑 Q4 (Bỏ)</option></select>',
    '<select id="inBlock"><option value="">Tự chọn khối lớn nhất</option></select>',
    '<label class="chk"><input type="checkbox" id="inHl" />⭐ Highlight</label>',
    '<button type="submit" class="btn-p">+ Add</button>',
    '</form></div>',
    '<div class="matrix">',
    '<div class="quad q1"><div class="qh"><span>🔥 Q1 · Làm ngay</span><span class="qs" id="cQ1">0</span></div><div id="listQ1"></div></div>',
    '<div class="quad q2"><div class="qh"><span>🎯 Q2 · Quan trọng</span><span class="qs" id="cQ2">0</span></div><div id="listQ2"></div></div>',
    '<div class="quad q3"><div class="qh"><span>⚡ Q3 · Gom cuối ca</span><span class="qs" id="cQ3">0</span></div><div id="listQ3"></div></div>',
    '<div class="quad q4"><div class="qh"><span>🗑 Q4 · Cắt bỏ</span><span class="qs" id="cQ4">0</span></div><div id="listQ4"></div></div>',
    '</div>',
    '<div class="card"><div class="actions">',
    '<button class="btn-d" id="btnReset">🧹 Reset bảng</button>',
    '<button class="btn-g" id="btnPush">🚀 Đẩy sang Calendar</button>',
    '</div></div>',
    '<div class="card" id="pendingCard" style="display:none">',
    '<div style="font-weight:800;font-size:.9rem;margin-bottom:6px">📌 Việc hôm nay còn chưa xong</div>',
    '<div id="pendingList"></div>',
    '</div>',
    '</div><div class="toast" id="toast"></div>',
    '<script>',
    'var draft=[];var wipLimit=4;var blocks=[];',
    'function toast(m){var e=document.getElementById("toast");e.textContent=m;e.classList.add("show");clearTimeout(window._tt);window._tt=setTimeout(function(){e.classList.remove("show")},3200);}',
    'function esc(s){return String(s||"").replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;");}',
    'function saveDraft(){try{localStorage.setItem("cc_draft_v1",JSON.stringify(draft));}catch(e){}}',
    'function loadDraft(){try{var r=localStorage.getItem("cc_draft_v1");draft=r?JSON.parse(r):[];}catch(e){draft=[];}}',
    'function renderMatrix(){',
    '  var qs=["Q1","Q2","Q3","Q4"],q12=0;',
    '  qs.forEach(function(q){',
    '    var arr=draft.filter(function(x){return x.quadrant===q;});',
    '    if(q==="Q1"||q==="Q2") q12+=arr.length;',
    '    document.getElementById("c"+q).textContent=arr.length;',
    '    var el=document.getElementById("list"+q);',
    '    if(!arr.length){el.innerHTML="<div class=\\"empty\\">Trống</div>";return;}',
    '    el.innerHTML=arr.map(function(it){',
    '      return "<div class=\\"item\\"><div><strong>"+(it.isHighlight?"⭐ ":"")+esc(it.title)+"</strong><div class=\\"item-meta\\">"+(it.targetBlock?"@"+esc(it.targetBlock):"Tự chọn khối lớn")+"</div></div><button class=\\"btn-d\\" style=\\"padding:3px 8px;border:0;background:transparent\\" onclick=\\"delItem(\'"+it.id+"\')\\">✕</button></div>";',
    '    }).join("");',
    '  });',
    '  var b=document.getElementById("wipBadge");b.textContent="Q1+Q2: "+q12+"/"+wipLimit;b.className="wip"+(q12>wipLimit?" warn":"");',
    '}',
    'function delItem(id){draft=draft.filter(function(x){return x.id!==id;});saveDraft();renderMatrix();}',
    'function renderBlocks(list){',
    '  blocks=list||[];var sel=document.getElementById("inBlock");',
    '  sel.innerHTML="<option value=\\"\\">Tự chọn khối lớn nhất</option>"+blocks.map(function(b){return "<option value=\\""+esc(b.title)+"\\">"+esc(b.time)+" — "+esc(b.title)+"</option>";}).join("");',
    '}',
    'function renderPending(list){',
    '  var card=document.getElementById("pendingCard");var box=document.getElementById("pendingList");',
    '  if(!list||!list.length){card.style.display="none";return;}',
    '  card.style.display="block";',
    '  box.innerHTML=list.map(function(p,i){',
    '    return "<div class=\\"pend-row\\"><span>"+(p.isHighlight?"⭐ ":"")+"["+esc(p.quadrant)+"] "+esc(p.title)+"</span><span style=\\"display:flex;gap:6px\\"><button onclick=\\"carry("+i+")\\">→ Sang mai</button><button onclick=\\"doneToday("+p.rowNum+")\\">✓ Xong</button></span></div>";',
    '  }).join("");',
    '  window._pend=list;',
    '}',
    'function carry(i){var p=window._pend[i];if(!p)return;draft.push({id:"d-"+Date.now()+"-"+i,title:p.title,quadrant:p.quadrant,targetBlock:p.targetBlock,isHighlight:p.isHighlight});saveDraft();renderMatrix();toast("Đã thêm vào bảng nháp!");}',
    'function doneToday(r){google.script.run.withSuccessHandler(function(res){toast("Đã đánh dấu xong!");loadServer(document.getElementById("targetDate").value);}).apiMarkPendingDone(r);}',
    'function loadServer(dateStr){',
    '  google.script.run.withSuccessHandler(function(data){',
    '    wipLimit=data.wipLimit||4;document.getElementById("targetDate").value=data.targetDate;',
    '    renderBlocks(data.blocks);renderPending(data.pendingToday);renderMatrix();',
    '  }).withFailureHandler(function(err){toast("Lỗi tải dữ liệu: "+err.message);}).apiGetPlannerData(dateStr||"");',
    '}',
    'document.getElementById("addForm").addEventListener("submit",function(e){',
    '  e.preventDefault();var t=document.getElementById("inTitle").value.trim();if(!t)return;',
    '  var q=document.getElementById("inQuad").value;var hl=document.getElementById("inHl").checked;',
    '  if(hl) q="Q1";',
    '  draft.push({id:"d-"+Date.now(),title:t,quadrant:q,targetBlock:document.getElementById("inBlock").value,isHighlight:hl});',
    '  document.getElementById("inTitle").value="";document.getElementById("inHl").checked=false;document.getElementById("inTitle").focus();',
    '  saveDraft();renderMatrix();',
    '});',
    'document.getElementById("btnReset").addEventListener("click",function(){',
    '  if(!draft.length){toast("Bảng đang trống rồi.");return;}',
    '  if(!confirm("Xóa sạch bảng nháp trên màn hình? (Dữ liệu đã lưu trong Sheet vẫn giữ nguyên)"))return;',
    '  draft=[];saveDraft();renderMatrix();toast("Đã reset bảng sạch sẽ!");',
    '});',
    'document.getElementById("btnPush").addEventListener("click",function(){',
    '  if(!draft.length){toast("Hãy thêm ít nhất 1 việc trước!");return;}',
    '  var btn=this;btn.disabled=true;btn.textContent="Đang đẩy...";',
    '  var dt=document.getElementById("targetDate").value;',
    '  google.script.run.withSuccessHandler(function(res){',
    '    btn.disabled=false;btn.textContent="🚀 Đẩy sang Calendar";',
    '    toast(res.msg);if(res.ok){draft=[];saveDraft();renderMatrix();loadServer(dt);}',
    '  }).withFailureHandler(function(err){btn.disabled=false;btn.textContent="🚀 Đẩy sang Calendar";toast("Lỗi: "+err.message);}).apiPushEisenhowerPlan({targetDate:dt,items:draft});',
    '});',
    'document.getElementById("targetDate").addEventListener("change",function(){loadServer(this.value);});',
    'if(localStorage.getItem("cc_theme")==="dark")document.documentElement.setAttribute("data-theme","dark");',
    'document.getElementById("btnTheme").addEventListener("click",function(){var d=document.documentElement.getAttribute("data-theme")==="dark";if(d){document.documentElement.removeAttribute("data-theme");localStorage.setItem("cc_theme","light");}else{document.documentElement.setAttribute("data-theme","dark");localStorage.setItem("cc_theme","dark");}});',
    'loadDraft();renderMatrix();loadServer("");',
    '</script></body></html>'
  ].join('\n');
}
