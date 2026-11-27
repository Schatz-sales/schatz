/**
 * Schatz Sales Cloud - サーバー側（Google Apps Script）
 *
 * このスクリプトは「Schatz Sales Cloud データ」スプレッドシートに紐づけて使います。
 * 顧客・営業カルテ・営業マスター・納品実績をシートに保存し、
 * 「許可ユーザー」シートに載っているGoogleアカウントだけに公開します。
 * 納品数量は、別のスプレッドシート「アドブルー受注管理表」の月ごとのタブ（R8.10 など）から読み取ります。
 */

var TZ = 'Asia/Tokyo';
var STATUSES = ['見込み', '商談中', '提案済み', '契約済み', '失注'];
var SOURCE_TAB_RE = /^R(\d{1,2})\.(\d{1,2})$/;

// 顧客の詳細項目（画面側 types.ts の EXTRA_FIELDS と同じ順序）
var EXTRA_KEYS = ['contact', 'customerCode', 'billingTo', 'closing', 'deliveryForm', 'cycle', 'accessories', 'deliveryNotes', 'priority', 'fleet', 'memo', 'contactStatus', 'lastContact', 'nextAction', 'remarks', 'source', 'dealer'];
var EXTRA_LABELS = ['先方の担当者', '顧客コード', '請求先', '締め・支払い', '納品形態', '給液サイクル', '付属品', '搬入注意点', '営業優先度', '保有車両', '攻略メモ', '接触状況', '最終接触日', '次回アクション', '備考', '取り込み元', '販売店'];

// 型: s=文字（シートでは書式を「書式なしテキスト」にする）、n=数値、d=日付(YYYY-MM-DD の文字)
var DEFS = {
  customers: {
    name: '顧客',
    header: ['ID', '会社名', '住所', '電話番号', '担当営業', '現在のAdBlue仕入先', '現在の購入単価(円/L)', '月間使用数量(L)', '商談ステータス', '更新者', '更新日時']
      .concat(EXTRA_LABELS),
    types: ['s', 's', 's', 's', 's', 's', 'n', 'n', 's', 's', 's'].concat(EXTRA_KEYS.map(function () { return 's'; }))
  },
  visits: {
    name: '営業カルテ',
    header: ['ID', '顧客ID', '訪問日', '商談内容', '顧客の課題', '提案内容', '次回アクション', '次回訪問予定日', '入力者', '更新者', '更新日時'],
    types: ['s', 's', 'd', 's', 's', 's', 's', 'd', 's', 's', 's']
  },
  reps: {
    name: '営業マスター',
    header: ['営業の名前'],
    types: ['s']
  },
  deliveries: {
    name: '納品実績',
    header: ['顧客ID', '年月'].concat(range31_().map(function (d) { return d + '日'; })),
    types: ['s', 's'].concat(range31_().map(function () { return 'n'; }))
  },
  faq: {
    name: 'FAQ',
    header: ['ID', 'カテゴリ', '質問', '回答', '並び順', '更新者', '更新日時'],
    types: ['s', 's', 's', 's', 'n', 's', 's']
  },
  allowed: {
    name: '許可ユーザー',
    header: ['メールアドレス', '名前（任意）', 'アクセスキー'],
    types: ['s', 's', 's']
  },
  settings: {
    name: '設定',
    header: ['項目', '値'],
    types: ['s', 's']
  }
};

function range31_() {
  var a = [];
  for (var i = 1; i <= 31; i++) a.push(i);
  return a;
}

// ---------------------------------------------------------------------------
// 画面の配信
// ---------------------------------------------------------------------------
function doGet() {
  // 専用リンク方式（GitHub Pages の画面から呼ぶ）では、画面は配信せず、動作確認の文字だけ返す
  return ContentService.createTextOutput('Schatz Sales Cloud API OK').setMimeType(ContentService.MimeType.TEXT);
}

// 画面（GitHub Pages）から呼べる関数の一覧。ここに無い名前は、呼び出せない
var PUBLIC_FNS = ['getAll', 'saveCustomer', 'deleteCustomer', 'saveVisit', 'deleteVisit', 'addRep', 'deleteRep',
  'saveDeliveries', 'listSheetMonths', 'readSheetMonth', 'saveDealers', 'importAllMonths', 'saveCustomers',
  'listCustomerSources', 'listCustomerTabs', 'readCustomerSource', 'listMembers', 'addMember', 'removeMember',
  'resetMemberKey', 'listFaq', 'saveFaq', 'saveFaqs', 'deleteFaq'];

// 今この通信をしている人（専用リンクのキーから決まる）
var CALLER_ = '';

function jsonOut_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** 画面からの呼び出し口。{k: 専用リンクのキー, fn: 関数名, args: [引数…]} を受け取る */
function doPost(e) {
  try {
    var req = JSON.parse(e && e.postData && e.postData.contents ? e.postData.contents : '{}');
    var email = emailByKey_(req.k);
    if (!email) return jsonOut_({ ok: false, error: 'BAD_KEY' });
    var fn = String(req.fn || '');
    if (PUBLIC_FNS.indexOf(fn) < 0) return jsonOut_({ ok: false, error: 'BAD_FN' });
    CALLER_ = email;
    var f = fnMap_()[fn];
    var v = f.apply(null, Array.isArray(req.args) ? req.args : []);
    return jsonOut_({ ok: true, v: v === undefined ? null : v });
  } catch (err) {
    return jsonOut_({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    CALLER_ = '';
  }
}

function fnMap_() {
  return {
    getAll: getAll, saveCustomer: saveCustomer, deleteCustomer: deleteCustomer, saveVisit: saveVisit, deleteVisit: deleteVisit,
    addRep: addRep, deleteRep: deleteRep, saveDeliveries: saveDeliveries, listSheetMonths: listSheetMonths,
    readSheetMonth: readSheetMonth, saveDealers: saveDealers, importAllMonths: importAllMonths, saveCustomers: saveCustomers,
    listCustomerSources: listCustomerSources, listCustomerTabs: listCustomerTabs, readCustomerSource: readCustomerSource,
    listMembers: listMembers, addMember: addMember, removeMember: removeMember, resetMemberKey: resetMemberKey,
    listFaq: listFaq, saveFaq: saveFaq, saveFaqs: saveFaqs, deleteFaq: deleteFaq
  };
}

/** キー → メールアドレス。見つからなければ空 */
function emailByKey_(key) {
  key = String(key || '').trim();
  if (key.length < 32) return '';
  var sh = sheet_(DEFS.allowed);
  var last = sh.getLastRow();
  var vals = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][2]).trim() === key && String(vals[i][0]).trim()) return String(vals[i][0]).trim().toLowerCase();
  }
  return '';
}

function newKey_() {
  return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
}

/** キーが空の人にキーを発行する */
function ensureKeys_() {
  withLock_(function () {
    var sh = sheet_(DEFS.allowed);
    var last = sh.getLastRow();
    if (last < 2) return;
    var vals = sh.getRange(2, 1, last - 1, 3).getValues();
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0]).trim() && !String(vals[i][2]).trim()) {
        sh.getRange(2 + i, 3, 1, 1).setNumberFormat('@').setValues([[newKey_()]]);
      }
    }
  });
}

/**
 * 【エディタから1回だけ実行】全員に専用キーを発行し、管理者のキーを「実行ログ」に表示する。
 * 各自のキーは、スプレッドシートの「許可ユーザー」シートのC列にも入る。
 */
function issueKeys() {
  var ss = SpreadsheetApp.getActive();
  ensureSheet_(ss, DEFS.allowed);
  ensureKeys_();
  var admin = adminEmail_();
  var list = keyedMembers_();
  var out = list.map(function (m) { return m.email + ' → ' + m.key; }).join('\n');
  Logger.log('専用キーを発行しました（許可ユーザーシートのC列にも入っています）\n' + out);
  return out;
}

function keyedMembers_() {
  var sh = sheet_(DEFS.allowed);
  var last = sh.getLastRow();
  var vals = last > 1 ? sh.getRange(2, 1, last - 1, 3).getValues() : [];
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var em = String(vals[i][0]).trim().toLowerCase();
    if (em) out.push({ email: em, name: String(vals[i][1] || ''), key: String(vals[i][2] || '').trim() });
  }
  return out;
}

// ---------------------------------------------------------------------------
// 初期設定（最初に1回だけ、エディタから実行する）
// ---------------------------------------------------------------------------
function initialSetup() {
  var ss = SpreadsheetApp.getActive();
  var al = ss.getSheetByName(DEFS.allowed.name);
  // 2回目以降は、許可されたユーザーだけが実行できる
  if (al && al.getLastRow() > 1) requireUser_();

  for (var k in DEFS) ensureSheet_(ss, DEFS[k]);

  var allowed = ss.getSheetByName(DEFS.allowed.name);
  if (allowed.getLastRow() < 2) {
    var me = String(Session.getActiveUser().getEmail() || Session.getEffectiveUser().getEmail() || '').toLowerCase();
    if (me) writeRows_(allowed, DEFS.allowed, 2, [[me, '管理者', newKey_()]]);
  }
  var settings = ss.getSheetByName(DEFS.settings.name);
  if (settings.getLastRow() < 2) writeRows_(settings, DEFS.settings, 2, [['受注管理表のID', '']]);
  return '初期設定が完了しました。';
}

function ensureSheet_(ss, def) {
  var sh = ss.getSheetByName(def.name) || ss.insertSheet(def.name);
  if (sh.getMaxColumns() < def.header.length) sh.insertColumnsAfter(sh.getMaxColumns(), def.header.length - sh.getMaxColumns());
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, def.header.length).setValues([def.header]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

// ---------------------------------------------------------------------------
// 許可ユーザーの確認（すべての公開関数の最初に呼ぶ）
// ---------------------------------------------------------------------------
function requireUser_() {
  if (CALLER_) return CALLER_; // 専用リンク経由（doPost で確認済み）
  var email = String(Session.getActiveUser().getEmail() || '').trim().toLowerCase();
  if (!email) throw new Error('NO_EMAIL');
  var sh = sheet_(DEFS.allowed);
  var last = sh.getLastRow();
  var vals = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim().toLowerCase() === email) return email;
  }
  throw new Error('NOT_ALLOWED:' + email);
}

// ---------------------------------------------------------------------------
// シートの読み書きの下請け（末尾が _ の関数は、画面から呼び出せない）
// ---------------------------------------------------------------------------
function sheet_(def) {
  var sh = SpreadsheetApp.getActive().getSheetByName(def.name);
  if (!sh) throw new Error('NOT_SETUP:' + def.name);
  // 項目が増えた版に更新したとき、足りない見出し列を自動で追加する
  var have = sh.getLastColumn();
  if (have < def.header.length) {
    if (sh.getMaxColumns() < def.header.length) sh.insertColumnsAfter(sh.getMaxColumns(), def.header.length - sh.getMaxColumns());
    sh.getRange(1, have + 1, 1, def.header.length - have).setValues([def.header.slice(have)]).setFontWeight('bold');
  }
  return sh;
}

function now_() {
  return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
}

function conv_(v, t) {
  if (t === 'n') {
    var n = Number(v);
    return isNaN(n) ? 0 : n;
  }
  if (v instanceof Date) return Utilities.formatDate(v, TZ, t === 'd' ? 'yyyy-MM-dd' : 'yyyy-MM-dd HH:mm:ss');
  return v === null || v === undefined ? '' : String(v);
}

function readRows_(def) {
  var sh = sheet_(def);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, def.types.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]).trim() === '') continue;
    var row = [];
    for (var j = 0; j < def.types.length; j++) row.push(conv_(vals[i][j], def.types[j]));
    out.push(row);
  }
  return out;
}

function writeRows_(sh, def, startRow, rows) {
  if (!rows.length) return;
  var needRows = startRow + rows.length - 1;
  if (sh.getMaxRows() < needRows) sh.insertRowsAfter(sh.getMaxRows(), needRows - sh.getMaxRows());
  if (sh.getMaxColumns() < def.types.length) sh.insertColumnsAfter(sh.getMaxColumns(), def.types.length - sh.getMaxColumns());
  for (var i = 0; i < def.types.length; i++) {
    if (def.types[i] !== 'n') sh.getRange(startRow, i + 1, rows.length, 1).setNumberFormat('@');
  }
  sh.getRange(startRow, 1, rows.length, def.types.length).setValues(rows);
}

function appendRows_(sh, def, rows) {
  writeRows_(sh, def, sh.getLastRow() + 1, rows);
}

/** 1列目が id と一致する行番号（なければ0） */
function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var vals = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === String(id)) return i + 2;
  }
  return 0;
}

/** 指定した列（1始まり）が value と一致する行を、下から順にすべて削除する */
function deleteRowsWhere_(sh, col, value) {
  var last = sh.getLastRow();
  if (last < 2) return;
  var vals = sh.getRange(2, col, last - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]) === String(value)) sh.deleteRow(i + 2);
  }
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function str_(x, max) {
  return String(x === null || x === undefined ? '' : x).slice(0, max || 2000);
}

function num_(x) {
  var n = Number(x);
  return isFinite(n) && n >= 0 ? n : 0;
}

function date_(x) {
  var s = String(x || '');
  return /^\d{4}-\d{2}-\d{2}$/.test(s) ? s : '';
}

// ---------------------------------------------------------------------------
// 顧客
// ---------------------------------------------------------------------------
function cleanCustomer_(c) {
  if (!c || !c.id) throw new Error('BAD_REQUEST');
  var status = String(c.status);
  var out = {
    id: str_(c.id, 100),
    companyName: str_(c.companyName, 200),
    address: str_(c.address, 300),
    phone: str_(c.phone, 50),
    salesRep: str_(c.salesRep, 100),
    currentSupplier: str_(c.currentSupplier, 200),
    currentUnitPrice: num_(c.currentUnitPrice),
    monthlyVolume: num_(c.monthlyVolume),
    status: STATUSES.indexOf(status) >= 0 ? status : STATUSES[0]
  };
  EXTRA_KEYS.forEach(function (k) { out[k] = str_(c[k], k === 'memo' || k === 'remarks' || k === 'deliveryNotes' ? 3000 : 500); });
  return out;
}

function customerRow_(c, who) {
  return [c.id, c.companyName, c.address, c.phone, c.salesRep, c.currentSupplier, c.currentUnitPrice, c.monthlyVolume, c.status, who, now_()]
    .concat(EXTRA_KEYS.map(function (k) { return c[k] || ''; }));
}

function rowToCustomer_(r) {
  var c = {
    id: r[0], companyName: r[1], address: r[2], phone: r[3], salesRep: r[4], currentSupplier: r[5],
    currentUnitPrice: r[6], monthlyVolume: r[7], status: r[8]
  };
  EXTRA_KEYS.forEach(function (k, i) { if (r[11 + i]) c[k] = r[11 + i]; });
  return c;
}

function saveCustomer(c) {
  var who = requireUser_();
  var cc = cleanCustomer_(c);
  return withLock_(function () {
    var sh = sheet_(DEFS.customers);
    var row = findRow_(sh, cc.id);
    writeRows_(sh, DEFS.customers, row || sh.getLastRow() + 1, [customerRow_(cc, who)]);
    return true;
  });
}

function deleteCustomer(id) {
  requireUser_();
  if (!id) throw new Error('BAD_REQUEST');
  return withLock_(function () {
    var cs = sheet_(DEFS.customers);
    var row = findRow_(cs, id);
    if (row) cs.deleteRow(row);
    deleteRowsWhere_(sheet_(DEFS.visits), 2, id);
    deleteRowsWhere_(sheet_(DEFS.deliveries), 1, id);
    return true;
  });
}

// ---------------------------------------------------------------------------
// 営業カルテ
// ---------------------------------------------------------------------------
function saveVisit(v) {
  var who = requireUser_();
  if (!v || !v.id || !v.customerId) throw new Error('BAD_REQUEST');
  var visitDate = date_(v.visitDate);
  if (!visitDate) throw new Error('BAD_REQUEST');
  var row = [
    str_(v.id, 100), str_(v.customerId, 100), visitDate,
    str_(v.content, 5000), str_(v.issues, 5000), str_(v.proposal, 5000), str_(v.nextAction, 2000),
    date_(v.nextVisitDate), str_(v.author, 100), who, now_()
  ];
  return withLock_(function () {
    var sh = sheet_(DEFS.visits);
    var r = findRow_(sh, row[0]);
    writeRows_(sh, DEFS.visits, r || sh.getLastRow() + 1, [row]);
    return true;
  });
}

function deleteVisit(id) {
  requireUser_();
  if (!id) throw new Error('BAD_REQUEST');
  return withLock_(function () {
    deleteRowsWhere_(sheet_(DEFS.visits), 1, id);
    return true;
  });
}

function rowToVisit_(r) {
  var v = {
    id: r[0], customerId: r[1], visitDate: r[2], content: r[3], issues: r[4], proposal: r[5],
    nextAction: r[6], nextVisitDate: r[7]
  };
  if (r[8]) v.author = r[8];
  return v;
}

// ---------------------------------------------------------------------------
// 営業マスター
// ---------------------------------------------------------------------------
function addRep(name) {
  requireUser_();
  var n = str_(name, 50).trim();
  if (!n) throw new Error('BAD_REQUEST');
  return withLock_(function () {
    var sh = sheet_(DEFS.reps);
    if (!findRow_(sh, n)) appendRows_(sh, DEFS.reps, [[n]]);
    return true;
  });
}

function deleteRep(name) {
  requireUser_();
  var n = str_(name, 50).trim();
  if (!n) throw new Error('BAD_REQUEST');
  return withLock_(function () {
    deleteRowsWhere_(sheet_(DEFS.reps), 1, n);
    return true;
  });
}

// ---------------------------------------------------------------------------
// 納品実績（月ごとの日別数量）
// ---------------------------------------------------------------------------
function cleanDelivery_(d) {
  if (!d || !d.customerId || !/^\d{4}-\d{2}$/.test(String(d.month))) throw new Error('BAD_REQUEST');
  var days = [];
  for (var i = 0; i < 31; i++) days.push(num_(d.days && d.days[i]));
  return { customerId: str_(d.customerId, 100), month: String(d.month), days: days };
}

/** 取り込み結果をまとめて保存する（新規顧客・新規営業・納品実績） */
function saveDeliveries(entries, newCustomers, newReps) {
  var who = requireUser_();
  return saveDeliveriesCore_(who, entries, newCustomers, newReps);
}

function saveDeliveriesCore_(who, entries, newCustomers, newReps) {
  entries = entries || [];
  newCustomers = newCustomers || [];
  newReps = newReps || [];
  if (entries.length > 2000 || newCustomers.length > 2000 || newReps.length > 200) throw new Error('BAD_REQUEST');
  var cleanEntries = entries.map(cleanDelivery_);
  var cleanCustomers = newCustomers.map(cleanCustomer_);
  var cleanReps = newReps.map(function (r) { return str_(r, 50).trim(); }).filter(function (r) { return r; });

  return withLock_(function () {
    // 顧客（すでにあるIDは追加しない）
    var cs = sheet_(DEFS.customers);
    var existingIds = {};
    readRows_(DEFS.customers).forEach(function (r) { existingIds[r[0]] = true; });
    var addC = cleanCustomers.filter(function (c) {
      if (existingIds[c.id]) return false;
      existingIds[c.id] = true;
      return true;
    });
    appendRows_(cs, DEFS.customers, addC.map(function (c) { return customerRow_(c, who); }));

    // 営業マスター
    var rs = sheet_(DEFS.reps);
    var existingReps = {};
    readRows_(DEFS.reps).forEach(function (r) { existingReps[r[0]] = true; });
    var addR = [];
    cleanReps.forEach(function (n) {
      if (!existingReps[n]) {
        existingReps[n] = true;
        addR.push([n]);
      }
    });
    appendRows_(rs, DEFS.reps, addR);

    // 納品実績: 同じ顧客・同じ月の行は置き換え、なければ末尾に追加
    var ds = sheet_(DEFS.deliveries);
    var oldLast = ds.getLastRow();
    var table = readRows_(DEFS.deliveries);
    var index = {};
    table.forEach(function (r, i) { index[r[0] + '|' + r[1]] = i; });
    cleanEntries.forEach(function (e) {
      var row = [e.customerId, e.month].concat(e.days);
      var key = e.customerId + '|' + e.month;
      if (index.hasOwnProperty(key)) {
        table[index[key]] = row;
      } else {
        index[key] = table.length;
        table.push(row);
      }
    });
    writeRows_(ds, DEFS.deliveries, 2, table);
    // 空行が詰まって行数が減った場合に、末尾の古い行を消す
    var stale = oldLast - 1 - table.length;
    if (stale > 0) ds.getRange(2 + table.length, 1, stale, DEFS.deliveries.types.length).clearContent();
    return true;
  });
}

// ---------------------------------------------------------------------------
// 全データの読み込み
// ---------------------------------------------------------------------------
function getAll() {
  var who = requireUser_();
  return {
    user: who,
    customers: readRows_(DEFS.customers).map(rowToCustomer_),
    visits: readRows_(DEFS.visits).map(rowToVisit_),
    reps: readRows_(DEFS.reps).map(function (r) { return r[0]; }),
    deliveries: readRows_(DEFS.deliveries).map(function (r) {
      return { customerId: r[0], month: r[1], days: r.slice(2) };
    })
  };
}

// ---------------------------------------------------------------------------
// 受注管理表（別のスプレッドシート）の月タブを読み取る
// ---------------------------------------------------------------------------
function getSetting_(name) {
  var rows = readRows_(DEFS.settings);
  for (var i = 0; i < rows.length; i++) if (rows[i][0] === name) return String(rows[i][1]).trim();
  return '';
}

function openById_(value) {
  var id = String(value || '').trim();
  if (!id) throw new Error('SOURCE_NOT_SET');
  var m = id.match(/\/d\/([a-zA-Z0-9_-]+)/); // URLをそのまま貼っても動くようにする
  if (m) id = m[1];
  try {
    return SpreadsheetApp.openById(id);
  } catch (e) {
    throw new Error('SOURCE_NOT_FOUND');
  }
}

function openSource_() {
  return openById_(getSetting_('受注管理表のID'));
}

function listSheetMonths() {
  requireUser_();
  var sheets = openSource_().getSheets();
  var out = [];
  for (var i = 0; i < sheets.length; i++) {
    var name = sheets[i].getName();
    var m = name.match(SOURCE_TAB_RE);
    if (!m) continue;
    var mm = ('0' + Number(m[2])).slice(-2);
    out.push({ key: name, month: (2018 + Number(m[1])) + '-' + mm }); // R8 = 令和8年 = 2026年
  }
  out.sort(function (a, b) { return a.month < b.month ? 1 : a.month > b.month ? -1 : 0; });
  return out;
}

function readSheetMonth(key) {
  requireUser_();
  if (!SOURCE_TAB_RE.test(String(key))) throw new Error('BAD_KEY');
  var sh = openSource_().getSheetByName(String(key));
  if (!sh) throw new Error('BAD_KEY');
  return parseSheetValues_(sh.getDataRange().getValues());
}

function cellStr_(v) {
  return String(v === null || v === undefined ? '' : v).trim();
}

/** 見出しの比較用: 全角→半角にそろえ、空白や改行をすべて取り除く */
function norm_(v) {
  // 日付の見出し（見た目は「1」「2」…でも中身は 2026/1/1 などの日付）は、「日」の数字にする
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'd');
  var s = String(v === null || v === undefined ? '' : v);
  try { s = s.normalize('NFKC'); } catch (e) {}
  return s.replace(/\s+/g, '');
}

/** 備考の「（○○様依頼分）」から販売店名（○○）を取り出す */
function dealerFromRemark_(v) {
  var t = String(v === null || v === undefined ? '' : v);
  try { t = t.normalize('NFKC'); } catch (e) {}
  t = t.replace(/\(\u682a\)/g, '\u3231').replace(/\(\u6709\)/g, '\u3232'); // (株)→㈱ (有)→㈲ に戻して、括弧と区別する
  var i = t.indexOf('依頼分');
  if (i < 0) return '';
  // 「○○様依頼分」「（○○依頼分）」「○○㈱大阪支店依頼分」のどれでも、依頼分の直前の○○を取り出す
  var head = t.slice(0, i).split(/[\n\r\u3001,]/).pop();
  head = head.replace(/^[\s(\uff08\u3010\[\u300c]+/, '');
  head = head.replace(/\s*\u69d8\s*(?:\u306e)?\s*$/, '');
  head = head.replace(/[\s)\uff09\u3011\]\u300d]+$/, '');
  head = head.replace(/^(?:\u5099\u8003|\u7d0d\u54c1)?[:\uff1a]\s*/, '');
  return head.replace(/^\s+|\s+$/g, '');
}

function cellNum_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : 0;
  var n = Number(String(v === null || v === undefined ? '' : v).normalize('NFKC').replace(/[,¥\s]/g, ''));
  return isFinite(n) ? n : 0;
}

/**
 * 「アドブルー受注管理表」の月タブ（シートの値の2次元配列）を読み取る。
 * 見出しは「日付(1〜31)の行」と「プラント・営業などの行」が同じ行でも、別々の2行でも読める。
 */
function parseSheetValues_(table) {
  var rowsStr = table.map(function (r) { return r.map(norm_); });
  var dayRow = -1, labelRow = -1;
  for (var i = 0; i < Math.min(rowsStr.length, 10); i++) {
    var cells = rowsStr[i];
    if (dayRow < 0 && cells.indexOf('1') >= 0 && cells.indexOf('28') >= 0) dayRow = i; // 28〜31日の月すべてに対応
    if (labelRow < 0 && cells.indexOf('営業') >= 0 && (cells.indexOf('単価') >= 0 || cells.indexOf('プラント') >= 0)) labelRow = i;
  }
  if (dayRow < 0 || labelRow < 0) {
    var seen = rowsStr.slice(0, 3).map(function (r, i) {
      return (i + 1) + '行目: ' + r.filter(function (x) { return x; }).slice(0, 12).join(' | ');
    }).join(' ／ ');
    return { month: null, rows: [], error: '見出しの行が見つかりません（' + (dayRow < 0 ? '日付の行' : '営業の行') + 'なし）。読めた内容 → ' + seen };
  }

  var label = rowsStr[labelRow];
  var dayHead = rowsStr[dayRow];
  var repCol = label.indexOf('営業');
  var dayCols = [];
  for (var d = 1; d <= 31; d++) {
    var idx = dayHead.indexOf(String(d), repCol);
    if (idx < 0 && d <= 28) return { month: null, rows: [], error: d + '日の列が見つかりません。' };
    dayCols.push(idx); // 29〜31日の列がない月（2月・30日までの月）は -1（数量0として扱う）
  }
  function col(name) { return label.indexOf(name); }
  var remarkCol = col('備考欄');
  if (remarkCol < 0) remarkCol = col('備考');
  if (remarkCol < 0) remarkCol = 9; // J列
  function at(r, name) { var k = col(name); return k < 0 ? '' : cellStr_(r[k]); }

  var month = null;
  for (var m = 0; m <= Math.max(dayRow, labelRow); m++) {
    var mm = (rowsStr[m][0] || '').match(/(\d{1,2})月度/);
    if (mm) { month = Number(mm[1]); break; }
  }

  var order = [];
  var byName = {};
  var diag = { remarkCol: remarkCol, remarkHead: label[remarkCol] || '', filled: 0, dealers: 0, samples: [] };
  for (var ri = Math.max(dayRow, labelRow) + 1; ri < table.length; ri++) {
    var r = table[ri];
    var name = cellStr_(r[0]);
    if (!name) continue; // 曜日の行や空行は読み飛ばす
    var days = dayCols.map(function (c) { return c < 0 ? 0 : cellNum_(r[c]); });
    var dealer = dealerFromRemark_(r[remarkCol]);
    var rm = cellStr_(r[remarkCol]);
    if (rm) { diag.filled++; if (diag.samples.length < 3) diag.samples.push(rm.slice(0, 30)); }
    if (dealer) diag.dealers++;
    if (byName.hasOwnProperty(name)) {
      byName[name].days = byName[name].days.map(function (v, i) { return v + days[i]; });
      if (!byName[name].dealer) byName[name].dealer = dealer;
    } else {
      byName[name] = {
        name: name,
        plant: at(r, 'プラント'),
        kind: at(r, '受注・定期'),
        cycle: at(r, '給液サイクル').replace(/\s+/g, ' '),
        price: col('単価') < 0 ? 0 : cellNum_(r[col('単価')]),
        rep: at(r, '営業'),
        dealer: dealer,
        days: days
      };
      order.push(name);
    }
  }
  return { month: month, rows: order.map(function (n) { return byName[n]; }), diag: diag };
}


// ---------------------------------------------------------------------------
// 自動取り込み（毎日12時台・18時台に、受注管理表の今月のタブを読み込む）
// ---------------------------------------------------------------------------
var SET_REGISTER = '自動取り込みで新しい取引先を顧客に登録';
var SET_LAST = '最終自動取り込み';

/** 会社名の照合用（画面側の normName と同じ規則） */
function normName_(s) {
  s = String(s === null || s === undefined ? '' : s);
  try { s = s.normalize('NFKC'); } catch (e) {}
  return s.replace(/[\s\u3000]/g, '').replace(/株式会社|\(株\)|有限会社|\(有\)|合同会社|\(同\)/g, '').toLowerCase();
}

function setSetting_(name, value) {
  var sh = sheet_(DEFS.settings);
  var r = findRow_(sh, name);
  writeRows_(sh, DEFS.settings, r || sh.getLastRow() + 1, [[name, value]]);
}

function ensureSetting_(name, value) {
  var sh = sheet_(DEFS.settings);
  if (!findRow_(sh, name)) writeRows_(sh, DEFS.settings, sh.getLastRow() + 1, [[name, value]]);
}

/** 1か月分の読み取り結果を、顧客と照合して保存する。戻り値は結果の説明文 */
function importParsed_(who, parsed, month, register) {
  var customers = readRows_(DEFS.customers).map(rowToCustomer_);
  var byNorm = {};
  customers.forEach(function (c) { byNorm[normName_(c.companyName)] = c; });
  var entries = {}, order = [], newCustomers = [], newReps = [], skipped = 0, dealers = {};

  parsed.rows.forEach(function (r) {
    var key = normName_(r.name);
    var c = byNorm[key];
    if (!c && register) {
      var total = r.days.reduce(function (a, b) { return a + b; }, 0);
      c = {
        id: 'c' + Utilities.getUuid().replace(/-/g, '').slice(0, 12),
        companyName: r.name, address: r.plant, phone: '', salesRep: r.rep, currentSupplier: '',
        currentUnitPrice: r.price, monthlyVolume: total, status: '契約済み'
      };
      newCustomers.push(c);
      byNorm[key] = c;
      if (r.rep) newReps.push(r.rep);
    }
    if (!c) { skipped++; return; }
    if (r.dealer) dealers[c.id] = r.dealer;
    if (entries[c.id]) {
      entries[c.id].days = entries[c.id].days.map(function (v, i) { return v + r.days[i]; });
    } else {
      entries[c.id] = { customerId: c.id, month: month, days: r.days.slice() };
      order.push(c.id);
    }
  });
  saveDeliveriesCore_(who, order.map(function (id) { return entries[id]; }), newCustomers, newReps);
  applyDealers_(dealers);
  return month + ': ' + order.length + '社を取り込み' + (newCustomers.length ? '（新規顧客' + newCustomers.length + '社）' : '') + (skipped ? '、未登録の' + skipped + '社は対象外' : '') + '、販売店' + Object.keys(dealers).length + '件';
}

/** 顧客の「販売店」を更新する（{顧客ID: 販売店名}）。変わるものだけ書き換える */
function applyDealers_(map) {
  var ids = Object.keys(map || {});
  if (!ids.length) return 0;
  return withLock_(function () {
    var sh = sheet_(DEFS.customers);
    var table = readRows_(DEFS.customers);
    var col = 11 + EXTRA_KEYS.indexOf('dealer');
    var changed = 0;
    table.forEach(function (r) {
      var v = map[r[0]];
      if (v && r[col] !== v) { r[col] = v; changed++; }
    });
    if (changed) writeRows_(sh, DEFS.customers, 2, table);
    return changed;
  });
}

/** 画面からの取り込み用（許可ユーザーのみ） */
function saveDealers(map) {
  requireUser_();
  var clean = {};
  Object.keys(map || {}).slice(0, 2000).forEach(function (k) { clean[str_(k, 60)] = str_(map[k], 100).trim(); });
  return applyDealers_(clean);
}

function autoImportRun_(now) {
  var who = '自動取り込み';
  var stamp = Utilities.formatDate(now, TZ, 'yyyy-MM-dd HH:mm');
  try {
    var register = getSetting_(SET_REGISTER) === 'はい';
    var ymd = Utilities.formatDate(now, TZ, 'yyyy-MM-dd').split('-').map(Number);
    var targets = [[ymd[0], ymd[1]]];
    if (ymd[2] <= 3) targets.push(ymd[1] === 1 ? [ymd[0] - 1, 12] : [ymd[0], ymd[1] - 1]); // 月初は前月分も更新
    var src = openSource_();
    var out = [];
    targets.forEach(function (t) {
      var tab = 'R' + (t[0] - 2018) + '.' + t[1];
      var sh = src.getSheetByName(tab);
      if (!sh) { out.push(tab + ': タブなし'); return; }
      var parsed = parseSheetValues_(sh.getDataRange().getValues());
      if (parsed.error) { out.push(tab + ': 読み取り失敗'); return; }
      out.push(importParsed_(who, parsed, t[0] + '-' + ('0' + t[1]).slice(-2), register));
    });
    var msg = stamp + ' 成功 / ' + out.join(' / ');
    setSetting_(SET_LAST, msg);
    return msg;
  } catch (e) {
    setSetting_(SET_LAST, stamp + ' 失敗 / ' + e.message);
    throw e;
  }
}

/** 12時・18時のトリガーから呼ばれる。画面や手動実行でも使える */
function autoImportThisMonth() {
  var email = String(Session.getActiveUser().getEmail() || '');
  if (email || CALLER_) requireUser_(); // 人が呼んだときは許可ユーザーだけ。トリガー実行（メールなし）はそのまま通す
  return autoImportRun_(new Date());
}

/** 自動取り込みを有効にする（エディタから1回だけ実行する。毎日12時台と18時台に動く） */
function setupAutoImport() {
  requireUser_();
  ensureSetting_(SET_REGISTER, 'いいえ');
  ensureSetting_(SET_LAST, '');
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'autoImportThisMonth') ScriptApp.deleteTrigger(t);
  });
  [12, 18].forEach(function (h) {
    ScriptApp.newTrigger('autoImportThisMonth').timeBased().everyDays(1).atHour(h).inTimezone(TZ).create();
  });
  return '毎日12時台と18時台の自動取り込みを設定しました。';
}

/**
 * 受注管理表のすべての月タブ（R8.6、R8.7 …）を、まとめて取り込む。
 * 初回だけ、エディタから手動で実行する。新しい取引先は顧客として登録する。
 */
function importAllMonths() {
  var who = requireUser_();
  var tabs = listSheetMonths(); // 月のタブだけ（原本・テストは含まれない）
  var src = openSource_();
  var out = [];
  var firstDiag = null;
  tabs.forEach(function (t) {
    var sh = src.getSheetByName(t.key);
    var parsed = parseSheetValues_(sh.getDataRange().getValues());
    if (parsed.error) { out.push(t.key + ': 読み取り失敗（' + parsed.error.slice(0, 40) + '）'); return; }
    out.push(importParsed_(who, parsed, t.month, true));
    if (parsed.diag && !firstDiag && parsed.diag.filled) firstDiag = parsed.diag;
  });
  if (firstDiag) out.push('備考欄=' + (firstDiag.remarkCol + 1) + '列目「' + firstDiag.remarkHead + '」、記入' + firstDiag.filled + '行、例：' + firstDiag.samples.join(' / '));
  var msg = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm') + ' 一括取り込み / ' + out.join(' / ');
  ensureSetting_(SET_LAST, '');
  setSetting_(SET_LAST, msg);
  return msg;
}

// ---------------------------------------------------------------------------
// 顧客のまとめ保存
// ---------------------------------------------------------------------------
/** 顧客をまとめて追加・更新する（リストの取り込み用）。担当営業が営業マスターになければ追加する */
function saveCustomers(list) {
  var who = requireUser_();
  list = list || [];
  if (list.length > 2000) throw new Error('BAD_REQUEST');
  var cleaned = list.map(cleanCustomer_);
  return withLock_(function () {
    var sh = sheet_(DEFS.customers);
    var table = readRows_(DEFS.customers);
    var index = {};
    table.forEach(function (r, i) { index[r[0]] = i; });
    cleaned.forEach(function (c) {
      var row = customerRow_(c, who);
      if (index.hasOwnProperty(c.id)) {
        table[index[c.id]] = row;
      } else {
        index[c.id] = table.length;
        table.push(row);
      }
    });
    writeRows_(sh, DEFS.customers, 2, table);

    var rs = sheet_(DEFS.reps);
    var have = {};
    readRows_(DEFS.reps).forEach(function (r) { have[r[0]] = true; });
    var add = [];
    cleaned.forEach(function (c) {
      var n = String(c.salesRep || '').trim();
      if (n && !have[n]) { have[n] = true; add.push([n]); }
    });
    appendRows_(rs, DEFS.reps, add);
    return true;
  });
}

// ---------------------------------------------------------------------------
// 顧客リスト（EUリスト・都道府県ごとの営業リスト）の取り込み
//   「設定」シートに  A列: 顧客リスト：○○   B列: スプレッドシートのURL  を1行ずつ書いておく
// ---------------------------------------------------------------------------
var SOURCE_PREFIX = '顧客リスト';

function customerSources_() {
  return readRows_(DEFS.settings).filter(function (r) {
    return String(r[0]).indexOf(SOURCE_PREFIX) === 0 && String(r[1]).trim() !== '';
  });
}

function listCustomerSources() {
  requireUser_();
  return customerSources_().map(function (r) {
    return { key: String(r[0]), label: String(r[0]).replace(/^顧客リスト[：:]?\s*/, '') || String(r[0]) };
  });
}

function openCustomerSource_(key) {
  var rows = customerSources_();
  for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === String(key)) return openById_(rows[i][1]);
  throw new Error('BAD_KEY');
}

function listCustomerTabs(key) {
  requireUser_();
  return openCustomerSource_(key).getSheets().map(function (s) { return s.getName(); });
}

/** 見出しの文字から、どの項目かを判定する */
function headerKey_(h) {
  var t = norm_(h).toLowerCase();
  if (!t) return '';
  var exact = {
    '会社名': 'companyName', '担当者': 'contact', 'eu担当者': 'contact',
    'tel/fax': 'phone', 'tel': 'phone', '電話番号': 'phone', '電話': 'phone',
    '請求先社名': 'billingTo', '請求先': 'billingTo',
    '郵便番号/住所': 'address', '所在地': 'address', '住所': 'address',
    '締め/支払い': 'closing', '納品形態': 'deliveryForm', '供給形態': 'deliveryForm', '給液サイクル': 'cycle',
    '付属品': 'accessories', '搬入注意点': 'deliveryNotes', '備考': 'remarks',
    '営業担当': 'salesRep', '担当営業': 'salesRep', '顧客コード': 'customerCode',
    '営業優先度': 'priority', '優先度': 'priority', '保有車両': 'fleet', '攻略メモ': 'memo',
    '現行仕入先': 'currentSupplier', '接触状況': 'contactStatus', '最終接触日': 'lastContact', '次回アクション': 'nextAction'
  };
  if (exact.hasOwnProperty(t)) return exact[t];
  if (t.indexOf('新単価') === 0) return 'priceNew';
  if (t.indexOf('単価') === 0 || t.indexOf('現行単価') === 0) return 'priceOld';
  if (t.indexOf('月間使用量') === 0 || t.indexOf('月間使用数量') === 0) return 'monthlyVolume';
  return '';
}

function textCell_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, TZ, 'yyyy-MM-dd');
  return String(v === null || v === undefined ? '' : v).replace(/\s*[\r\n]+\s*/g, ' ').trim();
}

/** 単価（円/L）として読める数字だけ返す。「BIB 3000」のような袋の値段は 0 にする */
function perLiter_(v) {
  var m = norm_(v).match(/\d+(\.\d+)?/);
  var n = m ? Number(m[0]) : 0;
  return n > 0 && n < 1000 ? n : 0;
}

function statusFromContact_(s) {
  var t = norm_(s);
  if (!t || t.indexOf('未') >= 0) return '見込み';
  if (t.indexOf('失注') >= 0 || t.indexOf('見送') >= 0 || t.indexOf('断') >= 0) return '失注';
  if (t.indexOf('契約') >= 0 || t.indexOf('成約') >= 0) return '契約済み';
  if (t.indexOf('提案') >= 0 || t.indexOf('見積') >= 0) return '提案済み';
  if (t.indexOf('訪問') >= 0 || t.indexOf('商談') >= 0 || t.indexOf('接触') >= 0) return '商談中';
  return '見込み';
}

/** 1つのタブ（2次元配列）を読み取る。見出しが見つからないタブは null */
function parseCustomerTable_(table, tabName, label) {
  var h = -1;
  for (var i = 0; i < Math.min(table.length, 15); i++) {
    var keys = table[i].map(headerKey_);
    if (keys.indexOf('companyName') >= 0 && keys.filter(function (k) { return k; }).length >= 3) { h = i; break; }
  }
  if (h < 0) return null;
  var colOf = {};
  table[h].forEach(function (cell, ci) {
    var k = headerKey_(cell);
    if (k && !colOf.hasOwnProperty(k)) colOf[k] = ci;
  });
  var kind = colOf.hasOwnProperty('billingTo') || colOf.hasOwnProperty('customerCode') ? 'EU' : 'SALES';
  var get = function (r, k) { return colOf.hasOwnProperty(k) ? textCell_(r[colOf[k]]) : ''; };
  var rows = [];
  for (var ri = h + 1; ri < table.length; ri++) {
    var r = table[ri];
    var name = get(r, 'companyName');
    if (!name) continue;
    var price = perLiter_(get(r, 'priceNew')) || perLiter_(get(r, 'priceOld'));
    var c = {
      companyName: name, address: get(r, 'address'), phone: get(r, 'phone'), salesRep: get(r, 'salesRep'),
      currentSupplier: kind === 'EU' ? 'Schatz' : get(r, 'currentSupplier'),
      currentUnitPrice: price,
      monthlyVolume: cellNum_(get(r, 'monthlyVolume')),
      status: kind === 'EU' ? '契約済み' : statusFromContact_(get(r, 'contactStatus')),
      source: label + ' / ' + tabName
    };
    EXTRA_KEYS.forEach(function (k) { if (k !== 'source') c[k] = get(r, k); });
    rows.push(c);
  }
  return { kind: kind, rows: rows };
}

/** 顧客リストを読み取る。tab が空なら、見出しのあるすべてのタブをまとめて読む */
function readCustomerSource(key, tab) {
  requireUser_();
  var ss = openCustomerSource_(key);
  var label = String(key).replace(/^顧客リスト[：:]?\s*/, '');
  var sheets = ss.getSheets().filter(function (s) { return !tab || s.getName() === tab; });
  if (!sheets.length) throw new Error('BAD_KEY');
  var rows = [], tabs = [], skipped = [];
  sheets.forEach(function (sh) {
    var p = parseCustomerTable_(sh.getDataRange().getValues(), sh.getName(), label);
    if (!p) { skipped.push(sh.getName()); return; }
    tabs.push({ name: sh.getName(), count: p.rows.length, kind: p.kind });
    rows = rows.concat(p.rows);
  });
  return { rows: rows, tabs: tabs, skipped: skipped };
}

// ---------------------------------------------------------------------------
// メンバー管理（管理者＝このスプレッドシートの所有者だけが追加・削除できる）
// ---------------------------------------------------------------------------
function adminEmail_() {
  try {
    var o = SpreadsheetApp.getActive().getOwner();
    return o ? String(o.getEmail() || '').trim().toLowerCase() : '';
  } catch (e) {
    return '';
  }
}

function requireAdmin_() {
  var me = requireUser_();
  var admin = adminEmail_();
  if (!admin || admin !== me) throw new Error('NOT_ADMIN');
  return me;
}

function appUrl_() {
  try {
    return String(ScriptApp.getService().getUrl() || '');
  } catch (e) {
    return '';
  }
}

function memberList_(withKeys) {
  ensureKeys_();
  return keyedMembers_().map(function (m) {
    return withKeys ? m : { email: m.email, name: m.name };
  });
}

function listMembers() {
  var me = requireUser_();
  var admin = adminEmail_();
  var isAdmin = !!admin && admin === me;
  return { members: memberList_(isAdmin), isAdmin: isAdmin, admin: admin, me: me, appUrl: '' };
}

function addMember(email, name) {
  requireAdmin_();
  var em = str_(email, 200).trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(em)) throw new Error('BAD_EMAIL');
  var nm = str_(name, 50).trim();
  var added = withLock_(function () {
    var sh = sheet_(DEFS.allowed);
    var last = sh.getLastRow();
    var vals = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0]).trim().toLowerCase() === em) return false;
    }
    appendRows_(sh, DEFS.allowed, [[em, nm, newKey_()]]);
    return true;
  });
  // 専用リンク方式では、スプレッドシートの共有は不要
  return { added: added, shared: false, shareError: '' };
}

/** 専用リンクを作り直す（古いリンクは使えなくなる） */
function resetMemberKey(email) {
  requireAdmin_();
  var em = str_(email, 200).trim().toLowerCase();
  if (!em) throw new Error('BAD_REQUEST');
  var done = withLock_(function () {
    var sh = sheet_(DEFS.allowed);
    var last = sh.getLastRow();
    var vals = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
    for (var i = 0; i < vals.length; i++) {
      if (String(vals[i][0]).trim().toLowerCase() === em) {
        sh.getRange(2 + i, 3, 1, 1).setNumberFormat('@').setValues([[newKey_()]]);
        return true;
      }
    }
    return false;
  });
  if (!done) throw new Error('BAD_REQUEST');
  return true;
}

function removeMember(email) {
  var me = requireAdmin_();
  var em = str_(email, 200).trim().toLowerCase();
  if (!em || em === me) throw new Error('BAD_REQUEST');
  withLock_(function () {
    var sh = sheet_(DEFS.allowed);
    var last = sh.getLastRow();
    for (var r = last; r >= 2; r--) {
      if (String(sh.getRange(r, 1, 1, 1).getValues()[0][0]).trim().toLowerCase() === em) sh.deleteRow(r);
    }
  });
  var unshared = true;
  try {
    SpreadsheetApp.getActive().removeEditor(em); // 以前の方式で共有していた場合の後始末
  } catch (e) {
    unshared = false;
  }
  return { unshared: unshared };
}

// ---------------------------------------------------------------------------
// 営業FAQ（許可ユーザーなら誰でも追加・編集できる）
// ---------------------------------------------------------------------------
function faqSheet_() {
  var ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(DEFS.faq.name)) ensureSheet_(ss, DEFS.faq);
  return sheet_(DEFS.faq);
}

function listFaq() {
  requireUser_();
  faqSheet_();
  return readRows_(DEFS.faq).map(function (r) {
    return { id: r[0], category: r[1], question: r[2], answer: r[3], order: r[4] };
  });
}

function faqRow_(f, who) {
  if (!f || !f.id) throw new Error('BAD_REQUEST');
  var q = str_(f.question, 500).trim();
  if (!q) throw new Error('BAD_REQUEST');
  return [str_(f.id, 100), str_(f.category, 100).trim(), q, str_(f.answer, 5000), num_(f.order), who, now_()];
}

function saveFaq(f) {
  var who = requireUser_();
  var row = faqRow_(f, who);
  return withLock_(function () {
    var sh = faqSheet_();
    var r = findRow_(sh, row[0]);
    writeRows_(sh, DEFS.faq, r || sh.getLastRow() + 1, [row]);
    return true;
  });
}

/** 初期のFAQをまとめて登録する（すでにある ID は上書きしない） */
function saveFaqs(list) {
  var who = requireUser_();
  var items = (list || []).slice(0, 200).map(function (f) { return faqRow_(f, who); });
  return withLock_(function () {
    var sh = faqSheet_();
    var have = {};
    readRows_(DEFS.faq).forEach(function (r) { have[r[0]] = true; });
    var add = items.filter(function (r) { return !have[r[0]]; });
    if (add.length) writeRows_(sh, DEFS.faq, sh.getLastRow() + 1, add);
    return add.length;
  });
}

function deleteFaq(id) {
  requireUser_();
  if (!id) throw new Error('BAD_REQUEST');
  return withLock_(function () {
    var sh = faqSheet_();
    var r = findRow_(sh, id);
    if (r) sh.deleteRow(r);
    return true;
  });
}
