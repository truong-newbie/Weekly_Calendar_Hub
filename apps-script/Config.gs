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
