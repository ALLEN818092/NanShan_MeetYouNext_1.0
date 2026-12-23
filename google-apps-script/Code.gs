/**
 * 南山未來大學｜未來學員小卡 —— 雲端紀錄（Google Apps Script）
 *
 * 用途：接收網頁送來的統計（造訪、開始體驗、場景體驗、完成小卡、願望、存圖），
 *       寫進這份 Google 試算表；並提供統計後台（網址加 #admin）讀取資料。
 *
 * 設定步驟（詳見 README「集中記錄與統計後台」）：
 *   1. 建立一份新的 Google 試算表 → 擴充功能 → Apps Script，把本檔內容整份貼上並儲存。
 *   2. 上方函式選單選「setup」→ 執行 → 依指示授權。執行紀錄會顯示「後台密碼」。
 *   3. 部署 → 新增部署作業 → 類型選「網頁應用程式」：
 *        執行身分：我；誰可以存取：所有人 → 部署，複製「網頁應用程式網址」。
 *   4. 把網址貼到 index.html 的 LOG_URL。
 *
 * 不會記錄：姓名、電話、Email、IP 位址。暱稱與願望若像電話或 Email 會被丟棄。
 */

var TZ = 'Asia/Taipei';
var SHEETS = {
  visit: { name: '造訪', head: ['時間', '頁面', '裝置代碼'] },
  start: { name: '開始體驗', head: ['時間', '裝置代碼'] },
  card:  { name: '小卡', head: ['時間', '小卡編號', '暱稱', '年齡', '性別', '興趣', '造型代碼', '裝置代碼', '護照印章'] },
  stamp: { name: '場景體驗', head: ['時間', '場景', '裝置代碼'] },
  wish:  { name: '願望', head: ['時間', '類型', '願望', '裝置代碼'] },
  save:  { name: '存圖', head: ['時間', '方式', '頁面', '裝置代碼'] }
};
var BAD = /@|\d[\d\s-]{6,}\d/;

/** 第一次使用時執行一次：建立工作表並產生後台密碼 */
function setup() {
  var props = PropertiesService.getScriptProperties();
  var parent = SpreadsheetApp.getActiveSpreadsheet();
  if (parent) props.setProperty('SPREADSHEET_ID', parent.getId());
  Object.keys(SHEETS).forEach(function (k) {
    var sh = sheet_(k), cfg = SHEETS[k];
    var headers = sh.getRange(1, 1, 1, cfg.head.length).getDisplayValues()[0];
    cfg.head.forEach(function (label, i) {
      if (!headers[i]) sh.getRange(1, i + 1).setValue(label);
    });
  });
  var key = props.getProperty('ADMIN_KEY');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('ADMIN_KEY', key);
  }
  Logger.log('後台密碼：' + key + '（請妥善保存，只給負責統計的同仁）');
}

/** 想換後台密碼時執行 */
function resetAdminKey() {
  PropertiesService.getScriptProperties().deleteProperty('ADMIN_KEY');
  setup();
}

function spreadsheet_() {
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('請先在綁定的試算表執行 setup');
  return SpreadsheetApp.openById(id);
}

function sheet_(type) {
  var cfg = SHEETS[type];
  var ss = spreadsheet_();
  var sh = ss.getSheetByName(cfg.name);
  if (!sh) {
    sh = ss.insertSheet(cfg.name);
    sh.appendRow(cfg.head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, cfg.head.length).setFontWeight('bold');
  }
  return sh;
}

// 去掉換行、限制長度，並避免被試算表當成公式（= + - @ 開頭）
function clean_(v, n) {
  var s = String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, n);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm:ss'); }

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 網頁送來的紀錄 */
function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > 2000) return json_({ ok: false });
    var o = JSON.parse(raw);
    var type = o.type;
    if (!Object.prototype.hasOwnProperty.call(SHEETS, type)) return json_({ ok: false });
    var t = now_(), dev = clean_(o.dev, 12), row;

    if (type === 'visit') row = [t, o.page === '手機小卡頁' ? '手機小卡頁' : '首頁', dev];
    if (type === 'start') row = [t, dev];
    if (type === 'card') {
      var code = String(o.code || '');
      if (!/^\d\d[mf][0-9a-g]{12,20}$/.test(code)) return json_({ ok: false });
      var nick = clean_(o.nick, 10);
      if (BAD.test(nick)) nick = '';
      row = [t, Number(o.no) || '', nick, Number(o.age) || '', o.g === 'm' ? '男' : '女', clean_(o.tagNames, 40), "'" + code, dev, clean_(o.stamps, 40)];
    }
    if (type === 'wish') {
      var text = clean_(o.text, 30);
      if (!text || BAD.test(text)) return json_({ ok: false });
      var kind = ['課程', '上課方式', '自由填寫'].indexOf(o.kind) >= 0 ? o.kind : '自由填寫';
      row = [t, kind, text, dev];
    }
    if (type === 'stamp') {
      var tags = ['運動健身', '飲食營養', '健康管理', '心靈成長', '財務健康', '永續公益', '藝術生活'];
      if (tags.indexOf(o.tag) < 0) return json_({ ok: false });
      row = [t, o.tag, dev];
    }
    if (type === 'save') row = [t, clean_(o.how, 12), o.page === '手機小卡頁' ? '手機小卡頁' : '首頁', dev];

    var lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try { sheet_(type).appendRow(row); } finally { lock.releaseLock(); }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  }
}

function rows_(type) {
  var sh = sheet_(type), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, SHEETS[type].head.length).getDisplayValues();
}

// 依「日期＋欄位」計數
function countBy_(rows, col) {
  var m = {};
  rows.forEach(function (r) {
    var k = String(r[0]).slice(0, 10) + '|' + (col == null ? '' : r[col]);
    m[k] = (m[k] || 0) + 1;
  });
  return Object.keys(m).map(function (k) { var p = k.split('|'); return { d: p[0], v: p[1], n: m[k] }; });
}

/** 統計後台讀取資料（需要後台密碼） */
function doGet(e) {
  var key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!key || !e || !e.parameter || e.parameter.key !== key) return json_({ ok: false, error: 'key' });
  return json_({
    ok: true,
    updated: Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm'),
    sheet: spreadsheet_().getUrl(),
    visits: countBy_(rows_('visit'), 1).map(function (x) { return { d: x.d, page: x.v, n: x.n }; }),
    starts: countBy_(rows_('start')).map(function (x) { return { d: x.d, n: x.n }; }),
    saves: countBy_(rows_('save'), 1).map(function (x) { return { d: x.d, how: x.v, n: x.n }; }),
    cards: rows_('card').map(function (r) { return { t: r[0], no: r[1], nick: r[2], age: r[3], g: r[4], tags: r[5], code: String(r[6]).replace(/^'/, ''), stamps: r[8] || '' }; }),
    stamps: countBy_(rows_('stamp'), 1).map(function (x) { return { d: x.d, tag: x.v, n: x.n }; }),
    wishes: rows_('wish').map(function (r) { return { t: r[0], kind: r[1], text: r[2] }; })
  });
}
