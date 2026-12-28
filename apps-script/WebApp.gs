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
