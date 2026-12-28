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
