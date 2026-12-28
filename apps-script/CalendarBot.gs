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
