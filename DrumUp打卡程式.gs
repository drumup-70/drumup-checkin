/**
 * Drum Up Studio 打卡系統
 * 放在 Google 試算表的 Apps Script（擴充功能 > Apps Script）
 *
 * 唯一需要修改的地方：下面的 CHANNEL_ID
 * 換成 LINE Login 頻道「Basic settings」裡的 Channel ID（一串數字）
 */
const CHANNEL_ID = '在這裡貼上你的Channel ID';

// QR Code 上的教室代碼 → 顯示名稱
const LOCATIONS = { shilin: '士林', yongchun: '永春' };
const TZ = 'Asia/Taipei';

const SHEET = {
  students: '學生名單',
  checkins: '打卡紀錄',
  payments: '繳費紀錄',
  greetings: '問候語'
};
// 學生名單的欄位位置
const C = { name: 1, lineId: 2, lineName: 3, total: 4, current: 5, last: 6, lastLoc: 7, note: 8 };

const DEFAULT_GREETINGS = [
  '今天喝咖啡了嗎？上課前記得補充水分！',
  '祝你有美好的一天，鼓棒準備好了嗎？',
  '今天也一起把節奏打穩吧！',
  '練習辛苦了，每一堂都在進步。',
  '先深呼吸，放鬆肩膀再開打。',
  '今天的你，比上週更有 groove！',
  '節拍器是你最好的朋友，今天也要好好相處。',
  '歡迎來到 Drum Up，準備好大聲一點了嗎？',
  '慢慢練，才能打得快。',
  '謝謝你今天準時出現，我們開始吧！'
];

/* ================= 試算表選單 ================= */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Drum Up')
    .addItem('登記繳費', 'showPayDialog')
    .addSeparator()
    .addItem('初始化工作表（第一次使用）', 'setup')
    .addSeparator()
    .addItem('設定 LINE Token', 'setLineToken')
    .addItem('套用圖文選單', 'applyRichMenu')
    .addItem('取消圖文選單（改回後台設定的選單）', 'removeRichMenu')
    .addToUi();
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  makeSheet_(ss, SHEET.students, ['姓名', 'LINE ID（自動填入）', 'LINE 名稱（自動填入）', '每期堂數', '目前堂數', '上次打卡', '上次教室', '備註']);
  makeSheet_(ss, SHEET.checkins, ['時間', '姓名', '教室', '這期第幾堂', 'LINE ID']);
  makeSheet_(ss, SHEET.payments, ['日期', '姓名', '金額', '購買堂數', '付款方式', '收款教室', '開始新的一期']);
  const g = makeSheet_(ss, SHEET.greetings, ['問候語（一行一則，打卡時隨機抽一則）']);
  if (g.getLastRow() < 2) {
    g.getRange(2, 1, DEFAULT_GREETINGS.length, 1).setValues(DEFAULT_GREETINGS.map(x => [x]));
  }
  ss.getSheetByName(SHEET.students).activate();
  SpreadsheetApp.getUi().alert('工作表建立完成！\n\n請在「學生名單」填入每位學生的姓名、每期堂數、目前堂數。\nLINE ID 和 LINE 名稱兩欄不用填，學生第一次掃描時會自動填入。');
}

function makeSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

/* ================= 打卡頁面呼叫的入口 ================= */

function doGet() {
  return ContentService.createTextOutput('Drum Up 打卡系統運作中');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const user = verifyToken_(req.idToken);
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      if (req.action === 'bind') out = bind_(user, req);
      else if (req.action === 'query') out = query_(user);
      else out = checkin_(user, req);
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    out = { status: 'error', message: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 向 LINE 確認是哪一位學生（無法偽造）
function verifyToken_(token) {
  if (!token) throw new Error('缺少登入資訊，請重新掃描 QR Code');
  const res = UrlFetchApp.fetch('https://api.line.me/oauth2/v2.1/verify', {
    method: 'post',
    payload: { id_token: token, client_id: CHANNEL_ID },
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) throw new Error('登入已過期，請關閉頁面後重新掃描 QR Code');
  const d = JSON.parse(res.getContentText());
  return { id: d.sub, name: d.name || '' };
}

/* ================= 打卡 ================= */

function checkin_(user, req) {
  const loc = LOCATIONS[req.loc];
  if (!loc) throw new Error('這個 QR Code 有誤，請找老師確認');

  const sh = sheet_(SHEET.students);
  const row = findRow_(sh, C.lineId, user.id);
  if (row < 0) return { status: 'needBind', lineName: user.name };

  const r = sh.getRange(row, 1, 1, 8).getValues()[0];
  const name = String(r[0]).trim();
  const total = Number(r[C.total - 1]) || 0;
  let current = Number(r[C.current - 1]) || 0;
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd');
  const last = r[C.last - 1] instanceof Date
    ? Utilities.formatDate(r[C.last - 1], TZ, 'yyyy/MM/dd')
    : String(r[C.last - 1]).trim();

  const already = last === today;
  if (!already) {
    current += 1;
    sh.getRange(row, C.current, 1, 3).setValues([[current, today, loc]]);
    sheet_(SHEET.checkins).appendRow([new Date(), name, loc, current, user.id]);
  }

  return {
    status: already ? 'already' : 'ok',
    name: name,
    loc: already ? (String(r[C.lastLoc - 1]) || loc) : loc,
    lesson: current,
    total: total,
    isLast: total > 0 && current === total,
    greeting: already ? '' : randomGreeting_(),
    history: history_(user.id, current),
    lastPay: lastPay_(name)
  };
}

/* ================= 查詢上課紀錄（不打卡） ================= */

function query_(user) {
  const sh = sheet_(SHEET.students);
  const row = findRow_(sh, C.lineId, user.id);
  if (row < 0) return { status: 'needBind', lineName: user.name };
  const r = sh.getRange(row, 1, 1, 8).getValues()[0];
  const name = String(r[0]).trim();
  const current = Number(r[C.current - 1]) || 0;
  return {
    status: 'query',
    name: name,
    lesson: current,
    total: Number(r[C.total - 1]) || 0,
    history: history_(user.id, current),
    lastPay: lastPay_(name)
  };
}

// 第一次使用：用名字對應學生名單
function bind_(user, req) {
  const next = () => (req.mode === 'query' ? query_(user) : checkin_(user, req));
  const name = String(req.name || '').trim();
  if (!name) return { status: 'bindFail', message: '請輸入你的名字' };
  const sh = sheet_(SHEET.students);
  if (findRow_(sh, C.lineId, user.id) > 0) return next();

  const row = findRow_(sh, C.name, name);
  if (row < 0) return { status: 'bindFail', message: '名單上找不到「' + name + '」，請確認名字和老師登記的一樣，或找老師協助' };
  if (String(sh.getRange(row, C.lineId).getValue()).trim()) {
    return { status: 'bindFail', message: '「' + name + '」已經綁定其他 LINE 帳號，請找老師協助' };
  }
  sh.getRange(row, C.lineId, 1, 2).setValues([[user.id, user.name]]);
  return next();
}

// 這期的上課紀錄（最近 current 筆）
function history_(lineId, current) {
  const sh = sheet_(SHEET.checkins);
  const n = sh.getLastRow() - 1;
  if (n < 1 || current < 1) return [];
  const rows = sh.getRange(2, 1, n, 5).getValues().filter(r => r[4] === lineId);
  return rows.slice(-current).map(r => ({
    date: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'M/d') : String(r[0]),
    loc: String(r[2]),
    lesson: Number(r[3]) || 0
  }));
}

function lastPay_(name) {
  const sh = sheet_(SHEET.payments);
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const rows = sh.getRange(2, 1, n, 4).getValues();
  for (let i = rows.length - 1; i >= 0; i--) {
    if (String(rows[i][1]).trim() === name) {
      return {
        date: rows[i][0] instanceof Date ? Utilities.formatDate(rows[i][0], TZ, 'M/d') : String(rows[i][0]),
        lessons: Number(rows[i][3]) || 0
      };
    }
  }
  return null;
}

function randomGreeting_() {
  const sh = sheet_(SHEET.greetings);
  const n = sh.getLastRow() - 1;
  if (n < 1) return '';
  const list = sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
  return list.length ? list[Math.floor(Math.random() * list.length)] : '';
}

/* ================= 登記繳費 ================= */

function showPayDialog() {
  const sh = sheet_(SHEET.students);
  const n = sh.getLastRow() - 1;
  const names = n < 1 ? [] : sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
  if (!names.length) {
    SpreadsheetApp.getUi().alert('「學生名單」還是空的，請先加入學生。');
    return;
  }
  const opts = names.map(x => '<option>' + esc_(x) + '</option>').join('');
  const html = HtmlService.createHtmlOutput(PAY_HTML.replace('{{OPTIONS}}', opts)).setWidth(360).setHeight(500);
  SpreadsheetApp.getUi().showModalDialog(html, '登記繳費');
}

function recordPayment(f) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET.students);
    const row = findRow_(sh, C.name, String(f.name).trim());
    if (row < 0) throw new Error('名單上找不到這位學生');
    const amount = Number(f.amount) || 0;
    const lessons = Number(f.lessons) || 0;
    if (lessons < 1) throw new Error('請輸入購買堂數');
    sheet_(SHEET.payments).appendRow([new Date(), f.name, amount, lessons, f.method, f.loc, f.newPeriod ? '是' : '否']);
    if (f.newPeriod) sh.getRange(row, C.total, 1, 3).setValues([[lessons, 0, '']]);
    return f.name + ' 已登記繳費 $' + amount.toLocaleString() + (f.newPeriod ? '，開始新的一期' : '');
  } finally {
    lock.releaseLock();
  }
}

const PAY_HTML = `
<style>
  body{font-family:"Noto Sans TC","PingFang TC","Microsoft JhengHei",sans-serif;font-size:14px;margin:0;padding:4px 2px}
  label{display:block;margin:0 0 12px;color:#555}
  select,input[type=number]{display:block;width:100%;box-sizing:border-box;margin-top:4px;padding:7px;font-size:14px;border:1px solid #ccc;border-radius:6px}
  .chk{display:flex;gap:8px;align-items:center;color:#222}
  button{width:100%;padding:10px;border:0;border-radius:8px;background:#8A1E2C;color:#fff;font-size:15px;font-weight:bold;cursor:pointer}
  button:disabled{opacity:.5}
  #msg{margin-top:10px;min-height:20px}
</style>
<form id="f">
  <label>學生<select name="name">{{OPTIONS}}</select></label>
  <label>金額<input type="number" name="amount" min="0" required placeholder="例：8000"></label>
  <label>購買堂數<input type="number" name="lessons" min="1" required value="10"></label>
  <label>付款方式<select name="method"><option>現金</option><option>轉帳</option><option>LINE Pay</option><option>其他</option></select></label>
  <label>收款教室<select name="loc"><option>士林</option><option>永春</option></select></label>
  <label class="chk"><input type="checkbox" name="newPeriod" checked> 開始新的一期（目前堂數歸零）</label>
  <button id="b">登記繳費</button>
  <div id="msg"></div>
</form>
<script>
  document.getElementById('f').addEventListener('submit', function(e){
    e.preventDefault();
    var f = e.target, b = document.getElementById('b'), m = document.getElementById('msg');
    b.disabled = true; m.textContent = '儲存中…';
    google.script.run
      .withSuccessHandler(function(t){ m.style.color='#2F6B4F'; m.textContent = t; setTimeout(function(){ google.script.host.close(); }, 1500); })
      .withFailureHandler(function(err){ m.style.color='#B4441C'; m.textContent = err.message; b.disabled = false; })
      .recordPayment({ name:f.name.value, amount:f.amount.value, lessons:f.lessons.value, method:f.method.value, loc:f.loc.value, newPeriod:f.newPeriod.checked });
  });
</script>`;

/* ================= 共用 ================= */

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('找不到「' + name + '」工作表，請先執行 Drum Up > 初始化工作表');
  return sh;
}

function findRow_(sh, col, value) {
  const n = sh.getLastRow() - 1;
  if (n < 1 || !value) return -1;
  const vals = sh.getRange(2, col, n, 1).getValues();
  for (let i = 0; i < n; i++) {
    if (String(vals[i][0]).trim() === value) return i + 2;
  }
  return -1;
}

function esc_(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/* ================= 圖文選單（含「我的上課紀錄」） ================= */

// 「預約體驗課」按鈕的網址：到 LINE 官方帳號後台 > 圖文選單 > 編輯，複製動作 A 的完整連結貼在這裡
const MENU_A_URL = '在這裡貼上預約體驗課的完整網址';

const RICHMENU_IMAGE_URL = 'https://drumup-70.github.io/drumup-checkin/richmenu.png';
const HISTORY_URL = 'https://liff.line.me/2012512325-UWgznr15?view=history';

function setLineToken() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('設定 LINE Token', '貼上 Messaging API 的 Channel access token（long-lived）：', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const t = res.getResponseText().trim();
  if (!t) { ui.alert('沒有輸入 Token'); return; }
  PropertiesService.getScriptProperties().setProperty('LINE_TOKEN', t);
  ui.alert('已儲存 Token，接下來可以執行「套用圖文選單」。');
}

function lineApi_(method, url, payload, contentType) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_TOKEN');
  if (!token) throw new Error('還沒設定 LINE Token，請先執行「Drum Up > 設定 LINE Token」');
  const opt = { method: method, headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true };
  if (payload !== undefined) {
    opt.contentType = contentType || 'application/json';
    opt.payload = contentType ? payload : JSON.stringify(payload);
  }
  const res = UrlFetchApp.fetch(url, opt);
  const code = res.getResponseCode();
  if (code >= 300) throw new Error('LINE 回應錯誤 ' + code + '：' + res.getContentText());
  const txt = res.getContentText();
  return txt ? JSON.parse(txt) : {};
}

function applyRichMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    if (MENU_A_URL.indexOf('http') !== 0) throw new Error('程式裡的 MENU_A_URL 還沒換成預約體驗課的網址');
    const area = (x, y, w, h, action) => ({ bounds: { x: x, y: y, width: w, height: h }, action: action });
    const uri = (label, u) => ({ type: 'uri', label: label, uri: u });
    const msg = (label, t) => ({ type: 'message', label: label, text: t });
    const menu = {
      size: { width: 2500, height: 1686 },
      selected: false,
      name: 'Drum UP 主選單（含上課紀錄）',
      chatBarText: '點我看課程🥁',
      areas: [
        area(0, 0, 833, 650, uri('預約體驗課', MENU_A_URL)),
        area(833, 0, 834, 650, msg('課程介紹', '課程介紹')),
        area(1667, 0, 833, 650, msg('學費方案', '學費方案')),
        area(0, 650, 833, 650, msg('上課地點', '上課地點')),
        area(833, 650, 834, 650, uri('學生作品', 'https://www.instagram.com/drumup.studio')),
        area(1667, 650, 833, 650, msg('問老師', '我想問老師問題')),
        area(0, 1300, 2500, 386, uri('我的上課紀錄', HISTORY_URL))
      ]
    };
    const created = lineApi_('post', 'https://api.line.me/v2/bot/richmenu', menu);
    const id = created.richMenuId;
    const img = UrlFetchApp.fetch(RICHMENU_IMAGE_URL, { muteHttpExceptions: true });
    if (img.getResponseCode() !== 200) throw new Error('讀不到選單圖片，請確認 richmenu.png 已上傳到 GitHub');
    lineApi_('post', 'https://api-data.line.me/v2/bot/richmenu/' + id + '/content', img.getBlob().getBytes(), 'image/png');
    lineApi_('post', 'https://api.line.me/v2/bot/user/all/richmenu/' + id);

    const props = PropertiesService.getScriptProperties();
    const old = props.getProperty('RICHMENU_ID');
    if (old && old !== id) { try { lineApi_('delete', 'https://api.line.me/v2/bot/richmenu/' + old); } catch (e) {} }
    props.setProperty('RICHMENU_ID', id);
    ui.alert('圖文選單已套用！\n\n手機上可能要關掉聊天室再打開，或等幾分鐘才會換成新選單。');
  } catch (e) {
    ui.alert('套用失敗：' + e.message);
  }
}

function removeRichMenu() {
  const ui = SpreadsheetApp.getUi();
  try {
    lineApi_('delete', 'https://api.line.me/v2/bot/user/all/richmenu');
    const props = PropertiesService.getScriptProperties();
    const old = props.getProperty('RICHMENU_ID');
    if (old) { try { lineApi_('delete', 'https://api.line.me/v2/bot/richmenu/' + old); } catch (e) {} }
    props.deleteProperty('RICHMENU_ID');
    ui.alert('已取消，學生會看到官方帳號後台設定的圖文選單。');
  } catch (e) {
    ui.alert('取消失敗：' + e.message);
  }
}
