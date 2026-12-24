/**
 * 南山未來大學｜未來城市・未來護照 —— 雲端紀錄與後台（Google Apps Script）
 *
 * 用途：接收網頁送來的統計（造訪、瀏覽步驟、開始體驗、場景體驗、完成小卡、願望、存圖），
 *       寫進這份 Google 試算表；並提供後台系統（網址加 #admin，需要密碼）讀取資料。
 *
 * 設定步驟（詳見 README「集中記錄與後台系統」）：
 *   1. 建立一份新的 Google 試算表 → 擴充功能 → Apps Script，把本檔內容整份貼上並儲存。
 *   2. 上方函式選單選「setup」→ 執行 → 依指示授權。執行紀錄會顯示「後台密碼」。
 *      想自訂密碼：專案設定 → 指令碼屬性 → 把 ADMIN_KEY 改成你要的密碼（至少 8 碼）。
 *   3. 部署 → 新增部署作業 → 類型選「網頁應用程式」：
 *        執行身分：我；誰可以存取：所有人 → 部署，複製「網頁應用程式網址」。
 *   4. 把網址貼到 index.html 的 LOG_URL。
 *
 * 願望山：所有裝置會讀同一份「願望」工作表（只回傳願望文字、類型與人數，不含時間、裝置代碼）。
 *   不想公開的願望：在「願望」工作表把該列的「隱藏」欄填 1（或直接刪除該列），約 30 秒內各裝置就不再顯示。
 * 熱度牆：所有裝置顯示同一份合計（領卡人數取「小卡」工作表、場景體驗次數取「場景體驗」工作表；只回傳數字）。
 *
 * 密碼只存在本專案的「指令碼屬性」，不會出現在網頁或 GitHub 上。
 * 密碼連續輸錯 10 次，後台會鎖定 15 分鐘。
 *
 * 不會記錄：姓名、電話、Email、IP 位址。裝置代碼是瀏覽器隨機產生的匿名代碼；
 * 裝置資訊只記「手機／平板／電腦、作業系統、瀏覽器、螢幕尺寸」這類分類。
 * 暱稱與願望若像電話或 Email 會被丟棄。
 */

var TZ = 'Asia/Taipei';
var SHEETS = {
  visit: { name: '造訪', head: ['時間', '頁面', '裝置代碼'] },
  start: { name: '開始體驗', head: ['時間', '裝置代碼'] },
  card:  { name: '小卡', head: ['時間', '小卡編號', '暱稱', '年齡', '性別', '興趣', '造型代碼', '裝置代碼', '護照印章'] },
  stamp: { name: '場景體驗', head: ['時間', '場景', '裝置代碼'] },
  wish:  { name: '願望', head: ['時間', '類型', '願望', '裝置代碼', '隱藏'] },
  save:  { name: '存圖', head: ['時間', '方式', '頁面', '裝置代碼'] },
  sess:  { name: '工作階段', head: ['時間', '時間戳', '工作階段', '裝置代碼', '裝置類型', '作業系統', '瀏覽器', '螢幕', '進入頁面'] },
  act:   { name: '行為紀錄', head: ['時間', '時間戳', '工作階段', '裝置代碼', '動作', '內容', '經過秒數'] }
};
var DIRECT = ['visit', 'start', 'card', 'stamp', 'wish', 'save'];
var ACTS = ['進入網站', '畫面', '開始體驗', '生成小卡', '直接逛城市', '進入場景', '完成挑戰', '離開場景', '獲得印章', '打開護照', '許願', '存圖', '離開網頁', '回到網頁'];
var TAGS = ['運動健身', '飲食營養', '健康管理', '心靈成長', '財務健康', '永續公益', '藝術生活'];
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

/** 想換一組隨機後台密碼時執行 */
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
    sh.getRange('A:A').setNumberFormat('@');   // 時間存成文字，避免被自動轉格式
    sh.appendRow(cfg.head);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, cfg.head.length).setFontWeight('bold');
  } else if (sh.getRange(1, cfg.head.length).getValue() === '') {
    // 舊版建立的工作表少了新欄位（例如「願望」的「隱藏」）：補上標題
    sh.getRange(1, 1, 1, cfg.head.length).setValues([cfg.head]).setFontWeight('bold');
  }
  return sh;
}

// 去掉換行、限制長度，並避免被試算表當成公式（= + - @ 開頭）
function clean_(v, n) {
  var s = String(v == null ? '' : v).replace(/[\r\n\t]+/g, ' ').trim().slice(0, n);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}
function fmt_(ms) { return Utilities.formatDate(new Date(ms), TZ, 'yyyy/MM/dd HH:mm:ss'); }
function now_() { return fmt_(Date.now()); }
function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function append_(type, rows) {
  if (!rows.length) return;
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = sheet_(type);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
  } finally { lock.releaseLock(); }
}

/** 網頁送來的紀錄、後台的查詢都走這裡 */
function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > 16000) return json_({ ok: false });
    var o = JSON.parse(raw);
    if (o.type === 'admin') return json_(admin_(o));
    if (o.type === 'acts') return json_(acts_(o));
    if (o.type === 'wishes') return json_(wishes_());
    if (o.type === 'wall') return json_(wall_());
    var type = o.type;
    if (DIRECT.indexOf(type) < 0) return json_({ ok: false });
    var t = now_(), dev = clean_(o.dev, 12), row;

    if (type === 'visit') row = [t, o.page === '手機小卡頁' ? '手機小卡頁' : '首頁', dev];
    if (type === 'start') row = [t, dev];
    if (type === 'card') {
      var code = String(o.code || '');
      if (!/^\d\d[mf][0-9a-g]{12,20}$/.test(code)) return json_({ ok: false });
      var nick = clean_(o.nick, 10);
      if (BAD.test(nick)) nick = '';
      row = [t, 0, nick, Number(o.age) || '', o.g === 'm' ? '男' : '女', clean_(o.tagNames, 40), "'" + code, dev, clean_(o.stamps, 40)];
      // 小卡編號由這裡統一發號：目前最大編號 + 1（所有平板、手機共用同一組流水號）
      // 把「小卡」工作表的測試資料整列刪掉，就會從 No.0001 重新開始
      var lock = LockService.getScriptLock();
      lock.waitLock(10000);
      try {
        var sh = sheet_('card'), last = sh.getLastRow(), max = 0;
        if (last > 1) {
          var v = sh.getRange(2, 2, last - 1, 1).getValues();
          for (var i = 0; i < v.length; i++) { var n = Number(v[i][0]) || 0; if (n > max) max = n; }
        }
        row[1] = max + 1;
        sh.getRange(last + 1, 1, 1, row.length).setValues([row]);
      } finally { lock.releaseLock(); }
      try { CacheService.getScriptCache().remove('wall'); } catch (e) {}
      return json_({ ok: true, no: row[1] });
    }
    if (type === 'wish') {
      var text = clean_(o.text, 30);
      if (!text || BAD.test(text)) return json_({ ok: false });
      var kind = ['課程', '上課方式', '自由填寫'].indexOf(o.kind) >= 0 ? o.kind : '自由填寫';
      row = [t, kind, text, dev, ''];
      try { CacheService.getScriptCache().remove('wishes'); } catch (e) {}
    }
    if (type === 'stamp') {
      if (TAGS.indexOf(o.tag) < 0) return json_({ ok: false });
      row = [t, o.tag, dev];
      try { CacheService.getScriptCache().remove('wall'); } catch (e) {}
    }
    if (type === 'save') row = [t, clean_(o.how, 12), o.page === '手機小卡頁' ? '手機小卡頁' : '首頁', dev];

    append_(type, [row]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false });
  }
}

/** 瀏覽步驟（網頁每隔幾秒整批送來） */
function acts_(o) {
  var list = o.list;
  if (!list || !list.length || list.length > 60) return { ok: false };
  var dev = clean_(o.dev, 12), now = Date.now(), rows = [], sess = [];
  list.forEach(function (x) {
    if (!x || ACTS.indexOf(x.a) < 0 || !/^[a-z0-9]{6,12}$/.test(String(x.sid))) return;
    var ago = Math.min(Math.max(Number(x.ago) || 0, 0), 15 * 60000), ts = now - ago;
    var ms = Math.min(Math.max(Number(x.ms) || 0, 0), 86400000);
    var d = clean_(x.d, 60);
    if (x.a === '許願' && BAD.test(d)) d = '';
    rows.push([fmt_(ts), ts, String(x.sid), dev, x.a, d, Math.round(ms / 1000)]);
    if (x.a === '進入網站' && x.info) {
      var i = x.info;
      sess.push([fmt_(ts), ts, String(x.sid), dev,
        ['手機', '平板', '電腦'].indexOf(i.type) >= 0 ? i.type : '其他',
        clean_(i.os, 16), clean_(i.br, 16), clean_(i.scr, 12), i.src === '手機小卡頁' ? '手機小卡頁' : '首頁']);
    }
  });
  append_('act', rows);
  append_('sess', sess);
  return { ok: true };
}

/* ======================= 後台 ======================= */

function admin_(o) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('admfail') || 0);
  if (fails >= 10) return { ok: false, error: 'locked' };
  var key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!key || typeof o.key !== 'string' || o.key !== key) {
    cache.put('admfail', String(fails + 1), 900);
    return { ok: false, error: 'key' };
  }
  var R = range_(o);
  if (o.op === 'device') return device_(String(o.dev || ''), R);
  return summary_(R);
}

function pad_(n) { return ('0' + n).slice(-2); }
// 把各種日期字串統一成 yyyy-MM-dd
function dkey_(v) {
  var m = String(v).match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  return m ? m[1] + '-' + pad_(m[2]) + '-' + pad_(m[3]) : '';
}
function range_(o) {
  var re = /^\d{4}-\d{2}-\d{2}$/, f = re.test(o.from) ? o.from : '', t = re.test(o.to) ? o.to : '';
  return {
    f: f, t: t,
    fts: f ? Utilities.parseDate(f + ' 00:00:00', TZ, 'yyyy-MM-dd HH:mm:ss').getTime() : 0,
    tts: t ? Utilities.parseDate(t + ' 00:00:00', TZ, 'yyyy-MM-dd HH:mm:ss').getTime() + 86400000 : 8.64e15
  };
}
function inRange_(v, R) { var k = dkey_(v); return (!R.f || k >= R.f) && (!R.t || k <= R.t); }

// 一般工作表：整張讀出來再依日期篩選
function rows_(type, R) {
  var sh = sheet_(type), n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, SHEETS[type].head.length).getDisplayValues().filter(function (r) { return inRange_(r[0], R); });
}
// 有時間戳的工作表（照時間附加）：用二分搜尋找起點，只讀需要的範圍
function tsRows_(type, R) {
  var sh = sheet_(type), n = sh.getLastRow(), w = SHEETS[type].head.length;
  if (n < 2) return [];
  var lo = 2, hi = n + 1;
  if (R.fts) {
    while (lo < hi) {
      var mid = (lo + hi) >> 1;
      if ((Number(sh.getRange(mid, 2).getValue()) || 0) < R.fts - 600000) lo = mid + 1; else hi = mid;
    }
  }
  if (lo > n) return [];
  return sh.getRange(lo, 1, n - lo + 1, w).getValues().filter(function (r) {
    var ts = Number(r[1]) || 0;
    return ts >= R.fts && ts < R.tts;
  });
}
function countBy_(rows, col) {
  var m = {};
  rows.forEach(function (r) {
    var k = dkey_(r[0]) + '|' + (col == null ? '' : r[col]);
    m[k] = (m[k] || 0) + 1;
  });
  return Object.keys(m).map(function (k) { var p = k.split('|'); return { d: p[0], v: p[1], n: m[k] }; });
}
function cardOf_(r) {
  return { t: r[0], no: r[1], nick: r[2], age: r[3], g: r[4], tags: r[5], code: String(r[6]).replace(/^'/, ''), dev: r[7] || '', stamps: r[8] || '' };
}
function sessOf_(r) {
  return { t: String(r[0]), ts: Number(r[1]), sid: String(r[2]), dev: String(r[3]), type: r[4], os: r[5], br: r[6], scr: String(r[7]), src: r[8] };
}

/** 總覽：統計、圖表、裝置列表需要的資料 */
function summary_(R) {
  var sess = tsRows_('sess', R).map(sessOf_), acts = tsRows_('act', R);
  var by = {};
  sess.forEach(function (s) { s.dur = 0; s.n = 0; s.f = ''; s.sp = 0; s.last = ''; s.sc = ''; by[s.sid] = s; });
  var sceneIn = {}, sceneDone = {}, sceneQuit = {}, views = {};
  acts.forEach(function (r) {
    var sid = String(r[2]), a = r[4], d = String(r[5]), s = by[sid];
    if (a === '進入場景') sceneIn[d] = (sceneIn[d] || 0) + 1;
    if (a === '完成挑戰') sceneDone[d] = (sceneDone[d] || 0) + 1;
    if (a === '離開場景') sceneQuit[d.replace(/（.*$/, '')] = (sceneQuit[d.replace(/（.*$/, '')] || 0) + 1;
    if (a === '畫面') views[d] = (views[d] || 0) + 1;
    if (!s) return;
    s.n++;
    s.dur = Math.max(s.dur, Number(r[6]) || 0);
    if (a === '畫面') { s.last = d; if (d === '未來城市' && s.f.indexOf('Y') < 0) s.f += 'Y'; }
    if (a === '進入場景') s.last = d;
    if (a === '開始體驗' && s.f.indexOf('S') < 0) s.f += 'S';
    if (a === '生成小卡' && s.f.indexOf('C') < 0) s.f += 'C';
    if (a === '直接逛城市' && s.f.indexOf('Y') < 0) s.f += 'Y';
    if (a === '許願' && s.f.indexOf('W') < 0) s.f += 'W';
    if (a === '獲得印章') s.sp++;
  });
  return {
    ok: true,
    updated: Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm'),
    sheet: spreadsheet_().getUrl(),
    from: R.f, to: R.t,
    visits: countBy_(rows_('visit', R), 1).map(function (x) { return { d: x.d, page: x.v, n: x.n }; }),
    starts: countBy_(rows_('start', R)).map(function (x) { return { d: x.d, n: x.n }; }),
    saves: countBy_(rows_('save', R), 1).map(function (x) { return { d: x.d, how: x.v, n: x.n }; }),
    cards: rows_('card', R).map(cardOf_),
    stamps: rows_('stamp', R).map(function (r) { return { t: r[0], tag: r[1], dev: r[2] }; }),
    wishes: rows_('wish', R).map(function (r) { return { t: r[0], kind: r[1], text: r[2], dev: r[3] }; }),
    sessions: sess,
    sceneIn: sceneIn, sceneDone: sceneDone, sceneQuit: sceneQuit, views: views
  };
}

/** 單一裝置：所有工作階段與每一步的瀏覽紀錄 */
function device_(dev, R) {
  if (!/^[A-Za-z0-9]{1,12}$/.test(dev)) return { ok: false, error: 'dev' };
  var sess = tsRows_('sess', R).filter(function (r) { return String(r[3]) === dev; }).map(sessOf_);
  var acts = tsRows_('act', R).filter(function (r) { return String(r[3]) === dev; }).slice(-3000)
    .map(function (r) { return { t: String(r[0]), ts: Number(r[1]), sid: String(r[2]), a: r[4], d: String(r[5]), s: Number(r[6]) || 0 }; });
  return {
    ok: true, dev: dev, sessions: sess, acts: acts,
    cards: rows_('card', R).filter(function (r) { return String(r[7]) === dev; }).map(cardOf_),
    wishes: rows_('wish', R).filter(function (r) { return String(r[3]) === dev; }).map(function (r) { return { t: r[0], kind: r[1], text: r[2] }; })
  };
}

/** 願望山（公開、不用密碼）：把願望依文字合併計數，只回傳文字、類型、人數；快取 30 秒 */
function wishes_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('wishes');
  if (hit) return JSON.parse(hit);
  var sh = sheet_('wish'), n = sh.getLastRow(), g = {}, total = 0;
  if (n > 1) {
    var v = sh.getRange(2, 1, n - 1, 5).getDisplayValues();
    for (var i = 0; i < v.length; i++) {
      var text = String(v[i][2]).replace(/^'/, '').trim(), hide = String(v[i][4]).trim();
      if (!text || BAD.test(text) || (hide && hide !== '0')) continue;
      total++;
      if (!g[text]) g[text] = { text: text, kind: v[i][1], n: 0, t: '' };
      g[text].n++;
      if (v[i][0] > g[text].t) g[text].t = v[i][0];
    }
  }
  var list = Object.keys(g).map(function (k) { return g[k]; })
    .sort(function (a, b) { return b.n - a.n || (b.t > a.t ? 1 : -1); }).slice(0, 200)
    .map(function (o) { return { text: o.text, kind: o.kind, n: o.n }; });
  var out = { ok: true, total: total, list: list };
  try { cache.put('wishes', JSON.stringify(out), 30); } catch (e) {}
  return out;
}

/** 熱度牆（公開）：所有裝置合計的領卡人數、各興趣票數、各場景體驗次數；只回傳數字，不含任何個別紀錄 */
function wall_() {
  var cache = CacheService.getScriptCache(), hit = cache.get('wall');
  if (hit) return JSON.parse(hit);
  var total = 0, tags = TAGS.map(function () { return 0; }), stamps = TAGS.map(function () { return 0; });
  var sc = sheet_('card'), n = sc.getLastRow();
  if (n > 1) {
    var v = sc.getRange(2, 2, n - 1, 5).getDisplayValues();
    for (var i = 0; i < v.length; i++) {
      if (!(Number(v[i][0]) > 0)) continue;
      total++;
      var picked = String(v[i][4]);
      TAGS.forEach(function (name, k) { if (picked.indexOf(name) >= 0) tags[k]++; });
    }
  }
  var ss = sheet_('stamp'), m = ss.getLastRow();
  if (m > 1) {
    var w = ss.getRange(2, 2, m - 1, 1).getDisplayValues();
    for (var j = 0; j < w.length; j++) { var k = TAGS.indexOf(String(w[j][0]).trim()); if (k >= 0) stamps[k]++; }
  }
  var out = { ok: true, total: total, tags: tags, stamps: stamps };
  try { cache.put('wall', JSON.stringify(out), 30); } catch (e) {}
  return out;
}

/** 舊版網址查詢已停用（密碼不再放在網址上） */
function doGet() {
  return json_({ ok: false, error: 'post' });
}
