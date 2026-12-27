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
