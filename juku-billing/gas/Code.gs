/**
 * 塾 請求・入金管理システム（Google スプレッドシート + Apps Script）
 *
 * 毎月の流れ（メニュー「🏫 塾請求」から実行）
 *   ① 請求を作成       … 契約・料金表・割引・臨時請求から全生徒の請求明細を自動作成し、前月との違いを表示
 *   ② 請求を確定してNSSデータ出力 … NSS（口座振替代行）に渡すCSVをドライブに出力
 *   ③ NSS結果を取り込む … 「NSS結果貼付」シートに貼った振替結果から入金を自動登録
 *   ④ 入金照合を更新   … 生徒ごとに 請求額 と 入金額 を突き合わせ、未入金・過不足を一覧化
 *   ⑤ 月次締め         … 会計明細（旧「作成項目」）・科目×学年区分の集計・生徒数推移を自動作成
 *
 * 人が入力するのは「生徒マスタ・契約・割引・臨時請求・入金（現金）」だけ。
 * それ以外のシート（灰色のタブ）はすべて自動で作られるので、手で書き換えない。
 */

// ───────────────────────── 定数 ─────────────────────────

var S = {
  HOME: 'ホーム', SETTINGS: '設定', STUDENTS: '生徒マスタ', GRADES: '学年マスタ', ITEMS: '科目マスタ',
  PRICES: '料金表', CONTRACTS: '契約', DISCOUNTS: '割引', EXTRAS: '臨時請求', PAYMENTS: '入金',
  NSS_RESULT: 'NSS結果貼付', BILLS: '請求明細', BILL_CHECK: '請求チェック', NSS_OUT: 'NSS出力',
  RECON: '入金照合', LEDGER: '会計明細', SUMMARY: '月次集計', COUNTS: '生徒数推移', CHECK: '入力チェック',
  LOG: '処理履歴', NOTES: '移行メモ'
};

/** 入力シートの列（この順で作成。既存シートは見出し名で読むので列の並べ替えは可） */
var HEAD = {};
HEAD[S.STUDENTS] = ['生徒ID', '氏名', 'ふりがな', '支払方法', 'NSS番号', '基準年度', '基準学年NO', '現在の学年', '学年区分',
  '入塾日', '退塾日', '休塾開始月', '休塾終了月', '兄弟グループ', 'スクマネNO', '入塾きっかけ', '備考', '選択用'];
HEAD[S.GRADES] = ['学年NO', '学年', '学年区分', '翌年度の学年NO', '表示順'];
HEAD[S.ITEMS] = ['明細NO', '勘定科目NO', '勘定科目', '勘定詳細', '割引区分', '備考', '選択用'];
HEAD[S.PRICES] = ['料金コード', '名称', '科目', '金額', '備考', '選択用'];
HEAD[S.CONTRACTS] = ['生徒', '科目', '料金コード', '金額', '数量', '開始月', '終了月', '請求する月', '内容メモ', '支払方法'];
HEAD[S.DISCOUNTS] = ['生徒', '対象', '方法', '値', '開始月', '終了月', '計上科目', '理由'];
HEAD[S.EXTRAS] = ['請求月', '生徒', '科目', '金額', '内容', '支払方法'];
HEAD[S.PAYMENTS] = ['入金日', '請求月', '生徒', '科目', '金額', '入金方法', '口座', '備考', '登録元', '登録日時'];
HEAD[S.BILLS] = ['請求月', '生徒ID', '氏名', '学年', '学年区分', '学年NO', '支払方法', 'NSS番号', '明細NO', '勘定科目NO',
  '勘定科目', '勘定詳細', '金額', '根拠', '内容'];
HEAD[S.LEDGER] = ['締め月', '請求月', '領収日付', '勘定科目NO', '勘定科目', '勘定詳細', '学年区分', '学年NO', '氏名',
  '収入金額', '勘定科目明細NO', '備考', '入金方法', '口座', '生徒ID'];
HEAD[S.LOG] = ['日時', '処理', '対象月', '内容', '実行者'];
HEAD[S.CHECK] = ['重要度', 'シート', '行', '内容'];

var INPUT_SHEETS = [S.SETTINGS, S.STUDENTS, S.GRADES, S.ITEMS, S.PRICES, S.CONTRACTS, S.DISCOUNTS, S.EXTRAS, S.PAYMENTS, S.NSS_RESULT];
var AUTO_SHEETS = [S.BILLS, S.BILL_CHECK, S.NSS_OUT, S.RECON, S.LEDGER, S.SUMMARY, S.COUNTS, S.CHECK, S.LOG];

/** 文字列として保存する列（年月が日付に化けないように） */
var TEXT_COLS = ['生徒ID', '請求月', '締め月', '開始月', '終了月', '請求する月', '休塾開始月', '休塾終了月', 'NSS番号',
  '対象月', '料金コード'];
var MONEY_COLS = ['金額', '収入金額', '請求額', '入金額', '差額', '今月合計', '前月合計', '値'];

var PAY_METHODS = ['NSS', '現金', '振込', '請求なし'];
var LINE_PAY = ['NSS', '現金', '振込'];  // 契約・臨時請求の行ごとの支払方法（空欄なら生徒の支払方法）
var IN_METHODS = ['NSS', '現金', '振込', '返金'];
var DISC_METHODS = ['率(%)', '定額(円)', '無料'];
var DISC_TARGETS = ['全て', '授業料', '講習', '教材', 'テスト対策', '模試', '英検', '施設費', 'その他'];
var LUMP = '（その月の請求全額）';

var SETTING_ROWS = [
  ['対象請求月', '', '今から作る請求の月（例: 2025-07）。メニュー「対象月を翌月へ進める」で更新'],
  ['締め月', '', '月次締めで会計明細を作る月（入金日の月）。空欄なら対象請求月'],
  ['年度の開始月', 4, '進級する月'],
  ['端数処理', '四捨五入', '割引の端数（四捨五入 / 切り捨て / 切り上げ）'],
  ['割引の計上科目', '1020', '割引の行に使う明細NO（割引シートで個別指定も可）'],
  ['NSS出力列', 'NSS番号,氏名,金額', 'NSSに渡すCSVの列（NSS番号 / 氏名 / 金額 / 請求月 / 件数 を並べる）'],
  ['NSS出力の見出し行', 'あり', 'あり / なし'],
  ['NSS出力の文字コード', 'Shift_JIS', 'Shift_JIS / UTF-8'],
  ['NSS結果のNSS番号列', 'NSS番号', 'NSS結果貼付シートの見出し名、または列の記号（例: A）'],
  ['NSS結果の金額列', '金額', '見出し名か列記号。空欄なら請求額どおり入金とみなす'],
  ['NSS結果の結果列', '結果', '見出し名か列記号。空欄なら全件成功とみなす'],
  ['NSS結果の成功とみなす値', '0,済,振替済,成功,OK', 'カンマ区切り'],
  ['NSS引落日', '', 'NSS取込で入金日にする日付。空欄なら取込した日'],
  ['NSS口座名', '桐信', '入金の「口座」欄に入る名前'],
  ['出力フォルダID', '', 'CSVを保存するGoogleドライブのフォルダID。空欄ならマイドライブ直下']
];

// ───────────────────────── メニュー ─────────────────────────

function onOpen() {
  SpreadsheetApp.getUi().createMenu('🏫 塾請求')
    .addItem('① 請求を作成（対象請求月）', 'menuCreateBills')
    .addItem('② 請求を確定してNSSデータを出力', 'menuConfirmAndExport')
    .addItem('③ NSS結果を取り込む', 'menuImportNssResult')
    .addItem('④ 入金照合を更新', 'menuReconcile')
    .addItem('⑤ 月次締め（会計明細・集計）', 'menuMonthlyClose')
    .addSeparator()
    .addItem('対象月を翌月へ進める', 'menuNextMonth')
    .addItem('入力チェックだけ行う', 'menuValidate')
    .addItem('生徒数推移を更新', 'menuStudentCounts')
    .addSeparator()
    .addItem('入金フォーム（スマホ用）を作成・更新', 'menuSetupForm')
    .addItem('資料を集めるフォルダを作って共有', 'menuCreateRequestFolders')
    .addItem('資料あつめナビの準備（管理者）', 'menuPrepareNavi')
    .addItem('資料あつめナビを開く', 'menuOpenNavi')
    .addItem('初期設定（最初に1回／シートが崩れたとき）', 'menuSetup')
    .addToUi();
}

/** 単純トリガー：入力を補助する（生徒IDの自動採番・学年の自動表示） */
function onEdit(e) {
  try {
    if (!e || !e.range) return;
    var sh = e.range.getSheet();
    var name = sh.getName();
    if (name === S.STUDENTS) {
      assignMissingStudentIds_(sh);
      refreshStudentGrades_();
    } else if (name === S.SETTINGS) {
      refreshStudentGrades_();
    }
  } catch (err) {
    // 入力の邪魔をしないよう、ここでのエラーは無視する
  }
}

// ───────────────────────── メニュー処理 ─────────────────────────

function menuCreateBills() {
  withLock_(function () {
    var ctx = loadContext_();
    var month = ctx.targetMonth;
    if (!month) return alert_('「設定」シートの「対象請求月」を入れてください（例: 2025-07）');
    refreshStudentGrades_(ctx);
    if (!runValidation_(ctx)) return;
    if (isConfirmed_(month)) {
      if (!confirm_(month + ' の請求はすでに確定済みです。作り直しますか？\n（NSSに出力済みのデータとずれる可能性があります）')) return;
    }
    var bills = buildBills(ctx, month);
    replaceMonthRows_(S.BILLS, '請求月', month, bills.map(billToRow_));
    var prevMonth = addMonths(month, -1);
    var prev = readBillsForMonth_(prevMonth);
    if (!prev.length) prev = buildBills(ctx, prevMonth);
    var check = compareBills(ctx, bills, prev);
    writeBillCheck_(month, prevMonth, check);
    var total = sum_(bills, 'amount');
    var changed = check.filter(function (c) { return c.status !== '同じ'; }).length;
    log_('請求作成', month, bills.length + '行 合計' + yen(total) + ' / 前月から変化 ' + changed + '名');
    updateHome_();
    activate_(S.BILL_CHECK);
    alert_(month + ' の請求を作成しました。\n\n' +
      '請求した生徒: ' + uniq_(bills.map(function (b) { return b.sid; })).length + '名\n' +
      '合計: ' + yen(total) + '\n' +
      '前月から変わった生徒: ' + changed + '名（「請求チェック」で色の付いた行を確認してください）\n\n' +
      '内容が正しければ「② 請求を確定してNSSデータを出力」へ進みます。');
  });
}

function menuConfirmAndExport() {
  withLock_(function () {
    var ctx = loadContext_();
    var month = ctx.targetMonth;
    var bills = readBillsForMonth_(month);
    if (!bills.length) return alert_(month + ' の請求がまだありません。先に「① 請求を作成」を実行してください。');
    var groups = aggregateNss(bills);
    var bad = groups.filter(function (g) { return g.amount <= 0; });
    var ok = groups.filter(function (g) { return g.amount > 0; });
    var cols = splitList_(ctx.settings['NSS出力列'] || 'NSS番号,氏名,金額');
    var rows = ok.map(function (g) {
      return cols.map(function (c) {
        if (c === 'NSS番号') return g.nss;
        if (c === '氏名') return g.names.join('・');
        if (c === '金額') return g.amount;
        if (c === '請求月') return month;
        if (c === '件数') return g.count;
        return '';
      });
    });
    writeSheet_(S.NSS_OUT, cols, rows);
    var withHeader = String(ctx.settings['NSS出力の見出し行'] || 'あり') !== 'なし';
    var csv = toCsv((withHeader ? [cols] : []).concat(rows));
    var fileName = 'NSS請求_' + month + '_' + fmtNow_('yyyyMMdd-HHmm') + '.csv';
    var url = saveCsv_(fileName, csv, ctx.settings['NSS出力の文字コード'], ctx.settings['出力フォルダID']);
    var total = sum_(ok, 'amount');
    log_('請求確定', month, 'NSS ' + ok.length + '口座 合計' + yen(total) + ' ' + url);
    updateHome_();
    activate_(S.NSS_OUT);
    var msg = month + ' の請求を確定しました。\n\nNSS口座振替: ' + ok.length + '件 合計 ' + yen(total) +
      '\nCSVファイル: ' + fileName + '\n（Googleドライブに保存。「処理履歴」シートにリンクがあります）';
    if (bad.length) msg += '\n\n※ 金額が0円以下のため出力しなかった口座: ' + bad.map(function (g) { return g.nss + '(' + g.names.join('・') + ')'; }).join(', ');
    alert_(msg);
  });
}

function menuImportNssResult() {
  withLock_(function () {
    var ctx = loadContext_();
    var month = ctx.targetMonth;
    var bills = readBillsForMonth_(month);
    if (!bills.length) return alert_(month + ' の請求がありません。先に「① 請求を作成」を実行してください。');
    var sh = sheet_(S.NSS_RESULT);
    var values = sh.getDataRange().getValues();
    var parsed = parseNssResult(values, ctx.settings);
    if (parsed.error) return alert_(parsed.error);
    var payDate = toDate_(ctx.settings['NSS引落日']) || new Date();
    var result = applyNssResult(ctx, bills, parsed.rows, month, payDate, readPayments_(ctx));
    if (result.payments.length) appendRows_(S.PAYMENTS, result.payments.map(function (p) { return paymentToRow_(ctx, p); }));
    var recon = reconcileAndWrite_(month);
    log_('NSS取込', month, '入金登録' + result.payments.length + '件 ' + yen(sum_(result.payments, 'amount')) +
      ' / 振替不能' + result.failed.length + '件 / 不明' + result.unknown.length + '件 / 重複スキップ' + result.skipped.length + '件');
    updateHome_();
    activate_(S.RECON);
    var msg = 'NSS振替結果を取り込みました（' + month + '）\n\n' +
      '入金を登録: ' + result.payments.length + '件 ' + yen(sum_(result.payments, 'amount')) + '\n' +
      '振替不能: ' + result.failed.length + '件' + (result.failed.length ? '（' + result.failed.join(', ') + '）' : '') + '\n';
    if (result.mismatch.length) msg += '金額が請求と違う: ' + result.mismatch.join(', ') + '\n';
    if (result.unknown.length) msg += '登録のないNSS番号: ' + result.unknown.join(', ') + '\n';
    if (result.skipped.length) msg += '取込済みのため飛ばした: ' + result.skipped.length + '件\n';
    msg += '\n入金照合: 未入金 ' + recon.counts['未入金'] + '名 / 一部入金 ' + recon.counts['一部入金'] + '名 / 過入金 ' + recon.counts['過入金'] + '名';
    alert_(msg);
  });
}

function menuReconcile() {
  withLock_(function () {
    var ctx = loadContext_();
    var recon = reconcileAndWrite_(ctx.targetMonth);
    updateHome_();
    activate_(S.RECON);
    alert_(ctx.targetMonth + ' の入金照合\n\n' + Object.keys(recon.counts).map(function (k) { return k + ': ' + recon.counts[k] + '名'; }).join('\n'));
  });
}

function menuMonthlyClose() {
  withLock_(function () {
    var ctx = loadContext_();
    var closeMonth = monthKey(ctx.settings['締め月']) || ctx.targetMonth;
    if (!closeMonth) return alert_('「設定」の対象請求月を入れてください。');
    var allBills = readAllBills_();
    var payments = readPayments_(ctx);
    var ledger = buildLedger(ctx, payments, allBills, closeMonth);
    replaceMonthRows_(S.LEDGER, '締め月', closeMonth, ledger.rows.map(ledgerToRow_));
    var recon = reconcileAndWrite_(ctx.targetMonth);
    writeSummary_(ctx, closeMonth, ledger.rows, allBills.filter(function (b) { return b.month === ctx.targetMonth; }), recon);
    writeStudentCounts_(ctx);
    log_('月次締め', closeMonth, '会計明細 ' + ledger.rows.length + '行 入金合計' + yen(sum_(ledger.rows, 'amount')) +
      (ledger.unknown ? ' / 内訳不明 ' + ledger.unknown + '件' : ''));
    updateHome_();
    activate_(S.SUMMARY);
    alert_(closeMonth + ' の月次締めをしました。\n\n会計明細: ' + ledger.rows.length + '行 / 入金合計 ' + yen(sum_(ledger.rows, 'amount')) +
      (ledger.unknown ? '\n\n※ 内訳がわからない入金が ' + ledger.unknown + '件あります（請求額と入金額が違う）。会計明細の「（内訳不明）」行を確認し、入金シートで「科目」を指定してください。' : '') +
      '\n\n「月次集計」「会計明細」「生徒数推移」シートを更新しました。');
  });
}

function menuNextMonth() {
  var ctx = loadContext_();
  var next = addMonths(ctx.targetMonth || monthKey(new Date()), 1);
  if (!confirm_('対象請求月を ' + ctx.targetMonth + ' → ' + next + ' に進めますか？')) return;
  setSetting_('対象請求月', next);
  setSetting_('締め月', '');
  setSetting_('NSS引落日', '');
  sheet_(S.NSS_RESULT).clearContents();
  refreshStudentGrades_();
  log_('対象月変更', next, ctx.targetMonth + ' → ' + next);
  updateHome_();
  alert_('対象請求月を ' + next + ' にしました。\n「NSS結果貼付」シートは空にしました。\n\n次は「① 請求を作成」です。');
}

function menuValidate() {
  var ctx = loadContext_();
  refreshStudentGrades_(ctx);
  if (runValidation_(ctx)) alert_('入力チェック：問題はありませんでした。');
}

function menuStudentCounts() {
  var ctx = loadContext_();
  writeStudentCounts_(ctx);
  activate_(S.COUNTS);
}

// ───────────────────────── 中核ロジック（シートに依存しない） ─────────────────────────

/** 対象月の請求明細を作る */
function buildBills(ctx, month) {
  var out = [];
  var rnd = rounder(ctx.settings['端数処理']);
  var defDisc = idOf(ctx.settings['割引の計上科目'] || '1020');
  ctx.students.forEach(function (st) {
    if (!isActive(st, month) || st.pay === '請求なし') return;
    var g = gradeOf(ctx, st, month);
    var lines = [];
    ctx.contracts.forEach(function (c) {
      if (c.sid !== st.id || !inRange(month, c.from, c.to) || !monthMatches(c.months, month)) return;
      var price = c.priceCode ? ctx.priceMap[c.priceCode] : null;
      var item = c.item || (price && price.item);
      var unit = c.amount !== null ? c.amount : (price ? price.amount : 0);
      lines.push({ item: item, amount: rnd(unit * (c.qty || 1)), source: '契約', memo: c.memo || (price ? price.name : ''), pay: c.pay });
    });
    ctx.extras.forEach(function (x) {
      if (x.sid === st.id && x.month === month) lines.push({ item: x.item, amount: x.amount, source: '臨時', memo: x.memo, pay: x.pay });
    });
    var base = lines.slice();
    ctx.discounts.forEach(function (d) {
      if (d.sid !== st.id || !inRange(month, d.from, d.to)) return;
      var targets = base.filter(function (l) { return l.amount > 0 && targetMatches(ctx, d.target, l.item); });
      var total = sum_(targets, 'amount');
      if (total <= 0) return;
      var off = d.method === '無料' ? total : d.method === '定額(円)' ? Math.min(d.value, total) : rnd(total * d.value / 100);
      if (!off) return;
      var label = d.method === '無料' ? '無料' : d.method === '定額(円)' ? yen(d.value) + '引' : d.value + '%引';
      var pays = uniq_(targets.map(function (l) { return l.pay || ''; }));
      lines.push({ item: d.item || defDisc, amount: -off, source: '割引', memo: (d.reason ? d.reason + ' ' : '') + '（' + (d.target || '全て') + ' ' + label + '）', pay: pays.length === 1 ? pays[0] : '' });
    });
    lines.forEach(function (l) {
      var it = ctx.itemMap[l.item] || {};
      out.push({
        month: month, sid: st.id, name: st.name, grade: g.name, division: g.division, gradeNo: g.no,
        pay: l.pay || st.pay, nss: st.nss, item: l.item, accountNo: it.accountNo, account: it.account, detail: it.detail,
        amount: l.amount, source: l.source, memo: l.memo
      });
    });
  });
  return out;
}

/** 生徒ごとの前月比較 */
function compareBills(ctx, cur, prev) {
  var by = function (rows) {
    var m = {};
    rows.forEach(function (b) { (m[b.sid] = m[b.sid] || []).push(b); });
    return m;
  };
  var c = by(cur), p = by(prev);
  var order = ctx.students.map(function (s) { return s.id; });
  Object.keys(c).concat(Object.keys(p)).forEach(function (id) { if (order.indexOf(id) < 0) order.push(id); });
  var res = [];
  uniq_(order).forEach(function (id) {
    if (!c[id] && !p[id]) return;
    var st = ctx.studentMap[id] || {};
    var ct = sum_(c[id] || [], 'amount'), pt = sum_(p[id] || [], 'amount');
    var desc = function (rows) {
      return (rows || []).map(function (b) { return (b.detail || b.account || b.item) + ' ' + yen(b.amount); }).join(' / ');
    };
    var status;
    if (!p[id]) status = '新規';
    else if (!c[id]) status = '請求なし';
    else if (ct !== pt || desc(c[id]) !== desc(p[id])) status = '変更';
    else status = '同じ';
    res.push({ sid: id, name: st.name || ((c[id] || p[id])[0].name), pay: st.pay || '', cur: ct, prev: pt, diff: ct - pt, status: status, detail: desc(c[id]), prevDetail: desc(p[id]) });
  });
  var rank = { '新規': 0, '請求なし': 1, '変更': 2, '同じ': 3 };
  res.sort(function (a, b) { return rank[a.status] - rank[b.status]; });
  return res;
}

/** NSS番号（口座）ごとに合算 */
function aggregateNss(bills) {
  var m = {}, order = [];
  bills.forEach(function (b) {
    if (b.pay !== 'NSS') return;
    var k = normNss(b.nss);
    if (!m[k]) { m[k] = { nss: b.nss, amount: 0, names: [], sids: [], count: 0 }; order.push(k); }
    m[k].amount += b.amount;
    m[k].count++;
    if (m[k].sids.indexOf(b.sid) < 0) { m[k].sids.push(b.sid); m[k].names.push(b.name); }
  });
  return order.map(function (k) { return m[k]; });
}

/** 貼り付けられたNSS結果を読む */
function parseNssResult(values, settings) {
  var hi = -1;
  for (var i = 0; i < values.length; i++) {
    if (values[i].some(function (v) { return String(v).trim() !== ''; })) { hi = i; break; }
  }
  if (hi < 0) return { error: '「NSS結果貼付」シートが空です。NSSから届いた振替結果（CSVやExcel）の中身を、A1セルから貼り付けてください。' };
  var header = values[hi].map(function (v) { return String(v).trim(); });
  var col = function (key, required) {
    var spec = String(settings[key] || '').trim();
    if (!spec) return required ? -2 : -1;
    var idx = header.indexOf(spec);
    if (idx >= 0) return idx;
    if (/^[A-Za-z]{1,2}$/.test(spec)) return letterToIndex(spec);
    return -2;
  };
  var cN = col('NSS結果のNSS番号列', true), cA = col('NSS結果の金額列', false), cR = col('NSS結果の結果列', false);
  var missing = [];
  if (cN === -2) missing.push('NSS番号列「' + (settings['NSS結果のNSS番号列'] || '') + '」');
  if (cA === -2) missing.push('金額列「' + settings['NSS結果の金額列'] + '」');
  if (cR === -2) missing.push('結果列「' + settings['NSS結果の結果列'] + '」');
  if (missing.length) {
    return { error: 'NSS結果の見出しが見つかりません: ' + missing.join(', ') + '\n\n貼り付けた見出し: ' + header.join(' / ') +
      '\n\n「設定」シートの「NSS結果の〜列」を、貼り付けた見出しの名前（または列の記号 A, B…）に合わせてください。' };
  }
  var okValues = splitList_(settings['NSS結果の成功とみなす値'] || '0,済,振替済,成功,OK');
  var rows = [];
  for (var r = hi + 1; r < values.length; r++) {
    var row = values[r];
    var nss = String(row[cN] === undefined ? '' : row[cN]).trim();
    if (!nss) continue;
    var res = cR >= 0 ? String(row[cR]).trim() : '';
    rows.push({
      nss: nss,
      amount: cA >= 0 ? num(row[cA]) : null,
      ok: cR < 0 || okValues.indexOf(nfkc(res)) >= 0,
      result: res
    });
  }
  return { rows: rows };
}

/** NSS結果 → 入金データ */
function applyNssResult(ctx, bills, rows, month, payDate, existingPayments) {
  var groups = {};
  aggregateNss(bills).forEach(function (g) { groups[normNss(g.nss)] = g; });
  var already = {};
  existingPayments.forEach(function (p) { if (p.source === 'NSS取込' && p.month === month) already[p.sid] = true; });
  var perStudent = {};
  bills.forEach(function (b) { if (b.pay === 'NSS') perStudent[b.sid] = (perStudent[b.sid] || 0) + b.amount; });
  var out = { payments: [], failed: [], unknown: [], mismatch: [], skipped: [] };
  var account = ctx.settings['NSS口座名'] || '';
  rows.forEach(function (r) {
    var g = groups[normNss(r.nss)];
    if (!g) { out.unknown.push(r.nss); return; }
    if (!r.ok) { out.failed.push(r.nss + '(' + g.names.join('・') + (r.result ? ' ' + r.result : '') + ')'); return; }
    var amount = r.amount === null || isNaN(r.amount) ? g.amount : r.amount;
    var add = function (sid, amt, note) {
      if (already[sid]) { out.skipped.push(sid); return; }
      out.payments.push({ date: payDate, month: month, sid: sid, item: '', amount: amt, method: 'NSS', account: account, note: note || '', source: 'NSS取込' });
    };
    if (amount === g.amount) {
      g.sids.forEach(function (sid) { add(sid, perStudent[sid]); });
    } else {
      out.mismatch.push(r.nss + '(請求' + yen(g.amount) + '/入金' + yen(amount) + ')');
      add(g.sids[0], amount, '要確認: NSS番号' + r.nss + 'の請求額' + yen(g.amount) + 'と違う');
    }
  });
  return out;
}

/** 生徒ごとの 請求額 と 入金額 の照合 */
function reconcile(ctx, bills, payments, month) {
  var bill = {}, paid = {}, last = {}, methods = {};
  bills.forEach(function (b) { if (b.month === month) bill[b.sid] = (bill[b.sid] || 0) + b.amount; });
  payments.forEach(function (p) {
    if (p.month !== month) return;
    paid[p.sid] = (paid[p.sid] || 0) + p.amount;
    if (p.date && (!last[p.sid] || p.date > last[p.sid])) last[p.sid] = p.date;
    (methods[p.sid] = methods[p.sid] || []).push(p.method);
  });
  var ids = uniq_(ctx.students.map(function (s) { return s.id; }).filter(function (id) { return id in bill || id in paid; })
    .concat(Object.keys(bill), Object.keys(paid)));
  var rows = ids.map(function (id) {
    var st = ctx.studentMap[id] || {};
    var b = bill[id] || 0, p = paid[id] || 0, status;
    if (!(id in bill) || b === 0) status = p ? '請求なし入金' : '入金済';
    else if (!p) status = '未入金';
    else if (p === b) status = '入金済';
    else if (p < b) status = '一部入金';
    else status = '過入金';
    return { sid: id, name: st.name || id, pay: st.pay || '', nss: st.nss || '', billed: b, paid: p, diff: p - b, status: status,
      last: last[id] || '', methods: uniq_(methods[id] || []).join('・') };
  });
  var rank = { '未入金': 0, '一部入金': 1, '過入金': 2, '請求なし入金': 3, '入金済': 4 };
  rows.sort(function (a, b) { return rank[a.status] - rank[b.status]; });
  var counts = { '未入金': 0, '一部入金': 0, '過入金': 0, '請求なし入金': 0, '入金済': 0 };
  rows.forEach(function (r) { counts[r.status]++; });
  return { rows: rows, counts: counts };
}

/** 会計明細（旧「作成項目」）：入金日が締め月の入金を科目別の行にする */
function buildLedger(ctx, payments, allBills, closeMonth) {
  var billsBy = {};
  allBills.forEach(function (b) { (billsBy[b.sid + '|' + b.month] = billsBy[b.sid + '|' + b.month] || []).push(b); });
  var rows = [], unknown = 0;
  payments.forEach(function (p) {
    if (!p.date || monthKey(p.date) !== closeMonth) return;
    var st = ctx.studentMap[p.sid] || { id: p.sid, name: p.sid };
    var g = gradeOf(ctx, st, p.month || closeMonth);
    var base = { closeMonth: closeMonth, month: p.month, date: p.date, division: g.division, gradeNo: g.no, name: st.name,
      method: p.method, bank: p.account, sid: p.sid };
    var mk = function (item, amount, note) {
      var it = ctx.itemMap[item] || {};
      var r = {};
      for (var k in base) r[k] = base[k];
      r.item = item; r.accountNo = it.accountNo; r.account = it.account; r.detail = it.detail; r.amount = amount; r.note = note || '';
      return r;
    };
    if (p.item) { rows.push(mk(p.item, p.amount, p.note)); return; }
    var all = billsBy[p.sid + '|' + p.month] || [];
    // 同じ支払方法の行（例: NSS引落分だけ）で金額が合えばその内訳、だめなら請求全体で合わせる
    var same = all.filter(function (b) { return b.pay === p.method; });
    var bl = same.length && sum_(same, 'amount') === p.amount ? same : all;
    if (bl.length && sum_(bl, 'amount') === p.amount) {
      bl.forEach(function (b) { rows.push(mk(b.item, b.amount, [b.memo, p.note].filter(String).join(' '))); });
    } else {
      unknown++;
      var r = mk('', p.amount, '請求額' + yen(sum_(bl, 'amount')) + 'と違うため内訳不明 ' + (p.note || ''));
      r.account = '（内訳不明）';
      rows.push(r);
    }
  });
  rows.sort(function (a, b) { return (a.date - b.date) || String(a.sid).localeCompare(String(b.sid)); });
  return { rows: rows, unknown: unknown };
}

/** 年度の生徒数推移（学年別・月別） */
function studentCounts(ctx, fiscalYear) {
  var start = Number(ctx.settings['年度の開始月'] || 4);
  var months = [];
  for (var i = 0; i < 12; i++) months.push(addMonths(fiscalYear + '-' + pad2(start), i));
  var grades = ctx.grades.filter(function (g) { return g.division && g.division !== '卒業'; })
    .sort(function (a, b) { return a.order - b.order; });
  var divisions = uniq_(grades.map(function (g) { return g.division; }));
  var cnt = {};
  var inc = function (k, m) { cnt[k + '|' + m] = (cnt[k + '|' + m] || 0) + 1; };
  months.forEach(function (m) {
    ctx.students.forEach(function (st) {
      if (isActive(st, m)) {
        var g = gradeOf(ctx, st, m);
        inc('G' + g.no, m); inc('D' + g.division, m); inc('T', m);
      }
      if (st.enroll === m) inc('IN', m);
      if (st.leave === m) inc('OUT', m);
    });
  });
  var rows = [];
  divisions.forEach(function (d) {
    grades.filter(function (g) { return g.division === d; }).forEach(function (g) {
      rows.push([g.name].concat(months.map(function (m) { return cnt['G' + g.no + '|' + m] || 0; })));
    });
    rows.push([d + ' 計'].concat(months.map(function (m) { return cnt['D' + d + '|' + m] || 0; })));
  });
  rows.push(['合計'].concat(months.map(function (m) { return cnt['T|' + m] || 0; })));
  rows.push(['入塾'].concat(months.map(function (m) { return cnt['IN|' + m] || 0; })));
  rows.push(['退塾'].concat(months.map(function (m) { return cnt['OUT|' + m] || 0; })));
  return { header: ['学年／月'].concat(months.map(function (m) { return Number(m.slice(5)) + '月'; })), rows: rows };
}

/** 入力チェック */
function validate(ctx) {
  var errs = [];
  var E = function (sheet, row, msg) { errs.push({ level: 'エラー', sheet: sheet, row: row, msg: msg }); };
  var W = function (sheet, row, msg) { errs.push({ level: '注意', sheet: sheet, row: row, msg: msg }); };
  var seen = {};
  ctx.students.forEach(function (s) {
    if (!s.id) E(S.STUDENTS, s.row, '生徒IDがありません（氏名を入れると自動で付きます）');
    else if (seen[s.id]) E(S.STUDENTS, s.row, '生徒ID ' + s.id + ' が重複しています（' + seen[s.id] + '行目と同じ）');
    else seen[s.id] = s.row;
    if (!s.name) E(S.STUDENTS, s.row, '氏名がありません');
    if (PAY_METHODS.indexOf(s.pay) < 0) E(S.STUDENTS, s.row, s.name + '：支払方法は ' + PAY_METHODS.join(' / ') + ' から選んでください');
    if (s.pay === 'NSS' && !s.nss) E(S.STUDENTS, s.row, s.name + '：支払方法がNSSなのにNSS番号がありません');
    if (s.baseGrade === null || !ctx.gradeMap[s.baseGrade]) E(S.STUDENTS, s.row, s.name + '：基準学年NOが学年マスタにありません');
    if (!s.baseYear) E(S.STUDENTS, s.row, s.name + '：基準年度がありません');
    if (s.enroll && s.leave && s.enroll > s.leave) W(S.STUDENTS, s.row, s.name + '：入塾日が退塾日より後になっています');
    if (s.enroll && ctx.targetMonth && s.enroll > addMonths(ctx.targetMonth, 6)) W(S.STUDENTS, s.row, s.name + '：入塾日 ' + s.enroll + ' が先すぎます（入力ミス？）');
    s.badDates.forEach(function (c) { E(S.STUDENTS, s.row, s.name + '：「' + c + '」が日付・年月として読めません'); });
  });
  var chkStudent = function (sheet, r) {
    if (!r.sid) { E(sheet, r.row, '生徒が選ばれていません'); return false; }
    if (!ctx.studentMap[r.sid]) { E(sheet, r.row, '生徒「' + r.sid + '」が生徒マスタにいません'); return false; }
    return true;
  };
  var chkItem = function (sheet, r, item, label) {
    if (item && !ctx.itemMap[item]) E(sheet, r.row, (label || '科目') + '「' + item + '」が科目マスタにありません');
  };
  var chkMonths = function (sheet, r) {
    r.badMonths.forEach(function (c) { E(sheet, r.row, '「' + c + '」が年月として読めません（例: 2025-07）'); });
    if (r.from && r.to && r.from > r.to) E(sheet, r.row, '開始月が終了月より後になっています');
  };
  ctx.contracts.forEach(function (c) {
    chkStudent(S.CONTRACTS, c);
    chkMonths(S.CONTRACTS, c);
    if (c.priceCode && !ctx.priceMap[c.priceCode]) E(S.CONTRACTS, c.row, '料金コード「' + c.priceCode + '」が料金表にありません');
    if (!c.item && !(c.priceCode && ctx.priceMap[c.priceCode])) E(S.CONTRACTS, c.row, '科目か料金コードを入れてください');
    chkItem(S.CONTRACTS, c, c.item);
    if (c.amount === null && !(c.priceCode && ctx.priceMap[c.priceCode])) E(S.CONTRACTS, c.row, '金額がありません（金額を入れるか料金コードを選ぶ）');
    if (c.amount !== null && isNaN(c.amount)) E(S.CONTRACTS, c.row, '金額が数字ではありません');
    if (c.months === false) E(S.CONTRACTS, c.row, '「請求する月」は 4,7,8 のように月の数字をカンマ区切りで（空欄なら毎月）');
    if (isNaN(c.qty)) E(S.CONTRACTS, c.row, '数量が数字ではありません');
    if (c.pay && LINE_PAY.indexOf(c.pay) < 0) E(S.CONTRACTS, c.row, '支払方法は空欄（生徒の支払方法どおり）か ' + LINE_PAY.join(' / '));
  });
  ctx.discounts.forEach(function (d) {
    chkStudent(S.DISCOUNTS, d);
    chkMonths(S.DISCOUNTS, d);
    if (DISC_METHODS.indexOf(d.method) < 0) E(S.DISCOUNTS, d.row, '方法は ' + DISC_METHODS.join(' / ') + ' から選んでください');
    if (d.method !== '無料' && (d.value === null || isNaN(d.value) || d.value <= 0)) E(S.DISCOUNTS, d.row, '値（%または円）を正の数で入れてください');
    if (d.method === '率(%)' && d.value > 100) E(S.DISCOUNTS, d.row, '率が100%を超えています');
    chkItem(S.DISCOUNTS, d, d.item, '計上科目');
    if (d.target && !targetValid(ctx, d.target)) E(S.DISCOUNTS, d.row, '対象「' + d.target + '」がわかりません（全て/授業料/講習… または 1001,1015 のような明細NO）');
  });
  ctx.extras.forEach(function (x) {
    chkStudent(S.EXTRAS, x);
    if (!x.month) E(S.EXTRAS, x.row, '請求月を入れてください（例: 2025-07）');
    chkMonths(S.EXTRAS, x);
    if (!x.item) E(S.EXTRAS, x.row, '科目を選んでください');
    chkItem(S.EXTRAS, x, x.item);
    if (x.amount === null || isNaN(x.amount)) E(S.EXTRAS, x.row, '金額を数字で入れてください（返金はマイナス）');
    if (x.pay && LINE_PAY.indexOf(x.pay) < 0) E(S.EXTRAS, x.row, '支払方法は空欄（生徒の支払方法どおり）か ' + LINE_PAY.join(' / '));
    var xs = ctx.studentMap[x.sid];
    if (xs && (x.pay || xs.pay) === 'NSS' && !xs.nss) E(S.EXTRAS, x.row, xs.name + '：NSSで請求するにはNSS番号が必要です');
  });
  ctx.payments.forEach(function (p) {
    chkStudent(S.PAYMENTS, p);
    if (!p.date) E(S.PAYMENTS, p.row, '入金日を入れてください');
    if (!p.month) E(S.PAYMENTS, p.row, '請求月を入れてください（どの月の請求に対する入金か）');
    chkMonths(S.PAYMENTS, p);
    chkItem(S.PAYMENTS, p, p.item);
    if (p.amount === null || isNaN(p.amount)) E(S.PAYMENTS, p.row, '金額を数字で入れてください');
    if (IN_METHODS.indexOf(p.method) < 0) W(S.PAYMENTS, p.row, '入金方法は ' + IN_METHODS.join(' / ') + ' から選んでください');
  });
  return errs;
}

// ───────────────────────── 純粋な補助関数 ─────────────────────────

function nfkc(v) { return String(v === null || v === undefined ? '' : v).normalize('NFKC').trim(); }
function idOf(v) { return nfkc(v).split(/\s+/)[0] || ''; }
function pad2(n) { return (n < 10 ? '0' : '') + n; }
function normNss(v) { var s = nfkc(v); return /^\d+$/.test(s) ? String(Number(s)) : s; }

function num(v) {
  if (v === null || v === undefined || v === '') return null;
  if (typeof v === 'number') return v;
  var s = nfkc(v).replace(/[,円¥\s]/g, '').replace(/^▲/, '-');
  if (s === '') return null;
  return Number(s);
}

/** Date / "2025-07" / "2025/7" / "2025年7月" → "2025-07"。読めなければ null */
function monthKey(v) {
  if (v === null || v === undefined || v === '') return null;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    if (isNaN(v.getTime())) return null;
    return v.getFullYear() + '-' + pad2(v.getMonth() + 1);
  }
  var m = nfkc(v).match(/^(\d{4})\D{1,2}(\d{1,2})/);
  if (!m) return null;
  var mo = Number(m[2]);
  if (mo < 1 || mo > 12) return null;
  return m[1] + '-' + pad2(mo);
}

function addMonths(key, n) {
  var y = Number(key.slice(0, 4)), m = Number(key.slice(5, 7)) - 1 + n;
  y += Math.floor(m / 12);
  m = ((m % 12) + 12) % 12;
  return y + '-' + pad2(m + 1);
}

function inRange(month, from, to) { return (!from || from <= month) && (!to || month <= to); }

/** "4,7,8" → [4,7,8]、空 → null（毎月）、不正 → false */
function parseMonthList(v) {
  var s = nfkc(v);
  if (!s || s === '毎月') return null;
  var parts = s.split(/[,、・\s/]+/).filter(String);
  var out = [];
  for (var i = 0; i < parts.length; i++) {
    var n = Number(parts[i].replace(/月$/, ''));
    if (!(n >= 1 && n <= 12) || Math.floor(n) !== n) return false;
    out.push(n);
  }
  return out;
}
function monthMatches(list, month) { return !list || list.indexOf(Number(month.slice(5))) >= 0; }

function isActive(st, month) {
  if (st.enroll && month < st.enroll) return false;
  if (st.leave && month > st.leave) return false;
  if (st.pauseFrom && inRange(month, st.pauseFrom, st.pauseTo)) return false;
  return true;
}

function fiscalYear(ctx, month) {
  var start = Number(ctx.settings['年度の開始月'] || 4);
  var y = Number(month.slice(0, 4)), m = Number(month.slice(5));
  return m >= start ? y : y - 1;
}

/** 基準年度・基準学年NO から、その月の学年を求める（4月に自動で進級） */
function gradeOf(ctx, st, month) {
  var no = st.baseGrade;
  var steps = month && st.baseYear ? fiscalYear(ctx, month) - st.baseYear : 0;
  for (var i = 0; i < steps && i < 20; i++) {
    var g0 = ctx.gradeMap[no];
    if (!g0 || g0.next === null || g0.next === no) break;
    no = g0.next;
  }
  var g = ctx.gradeMap[no] || {};
  return { no: no, name: g.name || '', division: g.division || '' };
}

function targetValid(ctx, target) {
  var t = nfkc(target);
  if (!t || t === '全て') return true;
  if (DISC_TARGETS.indexOf(t) >= 0) return true;
  return t.split(/[,、\s]+/).filter(String).every(function (x) { return !!ctx.itemMap[x]; });
}

function targetMatches(ctx, target, item) {
  var t = nfkc(target);
  if (!t || t === '全て') return true;
  if (DISC_TARGETS.indexOf(t) >= 0) return (ctx.itemMap[item] || {}).tag === t;
  return t.split(/[,、\s]+/).indexOf(String(item)) >= 0;
}

function rounder(mode) {
  var m = nfkc(mode);
  if (m === '切り捨て') return function (x) { return x < 0 ? -Math.floor(-x) : Math.floor(x); };
  if (m === '切り上げ') return function (x) { return x < 0 ? -Math.ceil(-x) : Math.ceil(x); };
  return function (x) { return x < 0 ? -Math.round(-x) : Math.round(x); };
}

function yen(n) { return (n < 0 ? '-' : '') + Math.abs(Math.round(n)).toString().replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '円'; }
function sum_(rows, key) { return rows.reduce(function (a, r) { return a + (Number(r[key]) || 0); }, 0); }
function uniq_(arr) { var s = {}, o = []; arr.forEach(function (x) { if (!s[x]) { s[x] = 1; o.push(x); } }); return o; }
function splitList_(s) { return nfkc(s).split(/[,、]/).map(function (x) { return x.trim(); }).filter(String); }
function letterToIndex(s) {
  s = s.toUpperCase();
  var n = 0;
  for (var i = 0; i < s.length; i++) n = n * 26 + (s.charCodeAt(i) - 64);
  return n - 1;
}
function toCsv(rows) {
  return rows.map(function (r) {
    return r.map(function (v) {
      var s = String(v === null || v === undefined ? '' : v);
      return /[",\r\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
    }).join(',');
  }).join('\r\n') + '\r\n';
}

// ───────────────────────── シートの読み込み ─────────────────────────

function ss_() {
  // Webアプリ（資料あつめナビ）から呼ばれたときは、準備のときに保存したIDで開く
  return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SS_ID'));
}
function sheet_(name) { return ss_().getSheetByName(name) || ss_().insertSheet(name); }

/** 見出し行で読む。戻り値: [{_row, 見出し: 値, ...}] */
function readTable_(name) {
  var sh = ss_().getSheetByName(name);
  if (!sh) return [];
  var v = sh.getDataRange().getValues();
  if (!v.length) return [];
  var h = v[0].map(function (x) { return String(x).trim(); });
  var out = [];
  for (var i = 1; i < v.length; i++) {
    var o = { _row: i + 1 }, any = false;
    for (var j = 0; j < h.length; j++) {
      if (!h[j]) continue;
      o[h[j]] = v[i][j];
      if (h[j] !== '選択用' && v[i][j] !== '' && v[i][j] !== null) any = true;
    }
    if (any) out.push(o);
  }
  return out;
}

function readSettings_() {
  var sh = ss_().getSheetByName(S.SETTINGS);
  var m = {};
  if (!sh) return m;
  sh.getDataRange().getValues().forEach(function (r) { if (r[0] !== '') m[String(r[0]).trim()] = r[1]; });
  return m;
}

function setSetting_(key, value) {
  var sh = sheet_(S.SETTINGS);
  var v = sh.getDataRange().getValues();
  for (var i = 0; i < v.length; i++) {
    if (String(v[i][0]).trim() === key) { sh.getRange(i + 1, 2).setNumberFormat('@').setValue(value); return; }
  }
  sh.appendRow([key, value, '']);
}

/** 入力シートを全部読んで、計算しやすい形にする */
function loadContext_() {
  var settings = readSettings_();
  var ctx = { settings: settings, targetMonth: monthKey(settings['対象請求月']) };
  ctx.grades = readTable_(S.GRADES).map(function (r) {
    var no = num(r['学年NO']), next = num(r['翌年度の学年NO']);
    return { no: no, name: nfkc(r['学年']), division: nfkc(r['学年区分']), next: next === null ? no : next, order: num(r['表示順']) || no };
  });
  ctx.gradeMap = {};
  ctx.grades.forEach(function (g) { ctx.gradeMap[g.no] = g; });
  ctx.items = readTable_(S.ITEMS).map(function (r) {
    return { item: idOf(r['明細NO']), accountNo: r['勘定科目NO'], account: nfkc(r['勘定科目']), detail: nfkc(r['勘定詳細']), tag: nfkc(r['割引区分']) };
  });
  ctx.itemMap = {};
  ctx.items.forEach(function (i) { ctx.itemMap[i.item] = i; });
  ctx.prices = readTable_(S.PRICES).map(function (r) {
    return { code: idOf(r['料金コード']), name: nfkc(r['名称']), item: idOf(r['科目']), amount: num(r['金額']) || 0 };
  });
  ctx.priceMap = {};
  ctx.prices.forEach(function (p) { ctx.priceMap[p.code] = p; });

  var dateCol = function (r, key, bad) {
    var v = r[key];
    if (v === '' || v === null || v === undefined) return null;
    var k = monthKey(v);
    if (!k) bad.push(key);
    return k;
  };
  ctx.students = readTable_(S.STUDENTS).map(function (r) {
    var bad = [];
    var st = {
      row: r._row, id: idOf(r['生徒ID']), name: nfkc(r['氏名']).replace(/\s+/g, ' '), pay: nfkc(r['支払方法']),
      nss: nfkc(r['NSS番号']), baseYear: num(r['基準年度']), baseGrade: num(r['基準学年NO']),
      enroll: dateCol(r, '入塾日', bad), leave: dateCol(r, '退塾日', bad),
      pauseFrom: dateCol(r, '休塾開始月', bad), pauseTo: dateCol(r, '休塾終了月', bad)
    };
    st.badDates = bad;
    return st;
  });
  ctx.studentMap = {};
  ctx.students.forEach(function (s) { if (s.id) ctx.studentMap[s.id] = s; });

  var months = function (r, keys) {
    var bad = [], out = {};
    keys.forEach(function (k) {
      var v = r[k];
      if (v === '' || v === null || v === undefined) { out[k] = null; return; }
      out[k] = monthKey(v);
      if (!out[k]) bad.push(String(v));
    });
    out.bad = bad;
    return out;
  };
  ctx.contracts = readTable_(S.CONTRACTS).map(function (r) {
    var m = months(r, ['開始月', '終了月']);
    var q = num(r['数量']);
    return { row: r._row, sid: idOf(r['生徒']), item: idOf(r['科目']), priceCode: idOf(r['料金コード']), amount: num(r['金額']),
      qty: q === null ? 1 : q, from: m['開始月'], to: m['終了月'], months: parseMonthList(r['請求する月']), memo: nfkc(r['内容メモ']),
      pay: nfkc(r['支払方法']), badMonths: m.bad };
  });
  ctx.discounts = readTable_(S.DISCOUNTS).map(function (r) {
    var m = months(r, ['開始月', '終了月']);
    return { row: r._row, sid: idOf(r['生徒']), target: nfkc(r['対象']) || '全て', method: nfkc(r['方法']), value: num(r['値']),
      from: m['開始月'], to: m['終了月'], item: idOf(r['計上科目']), reason: nfkc(r['理由']), badMonths: m.bad };
  });
  ctx.extras = readTable_(S.EXTRAS).map(function (r) {
    var m = months(r, ['請求月']);
    return { row: r._row, month: m['請求月'], sid: idOf(r['生徒']), item: idOf(r['科目']), amount: num(r['金額']), memo: nfkc(r['内容']),
      pay: nfkc(r['支払方法']), badMonths: m.bad };
  });
  ctx.payments = readPaymentsRaw_();
  return ctx;
}

function readPaymentsRaw_() {
  return readTable_(S.PAYMENTS).map(function (r) {
    var bad = [];
    var mk = r['請求月'] === '' ? null : monthKey(r['請求月']);
    if (r['請求月'] !== '' && !mk) bad.push(String(r['請求月']));
    var item = idOf(r['科目']);
    if (nfkc(r['科目']) === nfkc(LUMP) || /請求全額/.test(nfkc(r['科目']))) item = '';
    var amount = num(r['金額']);
    var method = nfkc(r['入金方法']);
    return { row: r._row, date: toDate_(r['入金日']), month: mk, sid: idOf(r['生徒']), item: item, amount: amount,
      method: method, account: nfkc(r['口座']), note: nfkc(r['備考']), source: nfkc(r['登録元']), badMonths: bad };
  });
}
function readPayments_(ctx) {
  return (ctx && ctx.payments ? ctx.payments : readPaymentsRaw_()).filter(function (p) { return p.sid && p.amount !== null && !isNaN(p.amount); });
}

function toDate_(v) {
  if (v === '' || v === null || v === undefined) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v.getTime()) ? null : v;
  var m = nfkc(v).match(/^(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

function readAllBills_() {
  return readTable_(S.BILLS).map(function (r) {
    return { month: monthKey(r['請求月']), sid: idOf(r['生徒ID']), name: nfkc(r['氏名']), grade: r['学年'], division: r['学年区分'],
      gradeNo: r['学年NO'], pay: nfkc(r['支払方法']), nss: nfkc(r['NSS番号']), item: idOf(r['明細NO']), accountNo: r['勘定科目NO'],
      account: r['勘定科目'], detail: r['勘定詳細'], amount: num(r['金額']) || 0, source: r['根拠'], memo: r['内容'] };
  });
}
function readBillsForMonth_(month) { return readAllBills_().filter(function (b) { return b.month === month; }); }

// ───────────────────────── シートへの書き込み ─────────────────────────

function billToRow_(b) {
  return [b.month, b.sid, b.name, b.grade, b.division, b.gradeNo, b.pay, b.nss, b.item, b.accountNo, b.account, b.detail, b.amount, b.source, b.memo];
}
function ledgerToRow_(r) {
  return [r.closeMonth, r.month, r.date, r.accountNo, r.account, r.detail, r.division, r.gradeNo, r.name, r.amount, r.item, r.note, r.method, r.bank, r.sid];
}
function paymentToRow_(ctx, p) {
  var st = ctx.studentMap[p.sid] || {};
  return [p.date, p.month, p.sid + ' ' + (st.name || ''), p.item, p.amount, p.method, p.account, p.note, p.source, new Date()];
}

/** シートを丸ごと書き換える（自動シート用） */
function writeSheet_(name, header, rows) {
  var sh = sheet_(name);
  sh.clearContents();
  sh.clearFormats();
  var data = [header].concat(rows);
  var width = Math.max.apply(null, data.map(function (r) { return r.length; }));
  data = data.map(function (r) { while (r.length < width) r.push(''); return r; });
  formatColumns_(sh, header, data.length);
  sh.getRange(1, 1, data.length, width).setValues(data);
  styleHeader_(sh, width);
  return sh;
}

/** 履歴を持つシート（請求明細・会計明細）で、指定月の行だけ入れ替える */
function replaceMonthRows_(name, keyCol, month, newRows) {
  var header = HEAD[name];
  var sh = sheet_(name);
  var v = sh.getDataRange().getValues();
  var h = v.length ? v[0].map(function (x) { return String(x).trim(); }) : [];
  var keep = [];
  if (h.join() === header.join()) {
    var k = h.indexOf(keyCol);
    for (var i = 1; i < v.length; i++) {
      if (v[i].every(function (x) { return x === '' || x === null; })) continue;
      if (monthKey(v[i][k]) !== month) keep.push(v[i]);
    }
  }
  var rows = keep.concat(newRows);
  var kc = header.indexOf(keyCol);
  rows.sort(function (a, b) { return String(monthKey(a[kc])).localeCompare(String(monthKey(b[kc]))); });
  writeSheet_(name, header, rows);
}

function appendRows_(name, rows) {
  if (!rows.length) return;
  var sh = sheet_(name);
  var start = sh.getLastRow() + 1;
  var header = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(function (x) { return String(x).trim(); });
  var missing = HEAD[name].filter(function (h) { return header.indexOf(h) < 0; });
  if (missing.length) throw new Error('「' + name + '」シートに列「' + missing.join('、') + '」がありません。メニューの「初期設定」を実行してください。');
  // 見出し名で並べ直す（利用者が列を足したり並べ替えたりしていても大丈夫なように）
  var mapped = rows.map(function (r) { return header.map(function (h) { var i = HEAD[name].indexOf(h); return i < 0 ? '' : r[i]; }); });
  formatColumns_(sh, header, start + rows.length);
  sh.getRange(start, 1, mapped.length, header.length).setValues(mapped);
}

function formatColumns_(sh, header, nRows) {
  header.forEach(function (h, i) {
    var r = sh.getRange(2, i + 1, Math.max(nRows, 2), 1);
    if (TEXT_COLS.indexOf(h) >= 0) r.setNumberFormat('@');
    else if (MONEY_COLS.indexOf(h) >= 0) r.setNumberFormat('#,##0;[Red]-#,##0');
    else if (/日$|日付$/.test(h)) r.setNumberFormat('yyyy/mm/dd');
    else if (h === '登録日時' || h === '日時') r.setNumberFormat('yyyy/mm/dd hh:mm');
  });
}

function styleHeader_(sh, width) {
  sh.getRange(1, 1, 1, width).setFontWeight('bold').setBackground('#e8eef7');
  sh.setFrozenRows(1);
}

function writeBillCheck_(month, prevMonth, check) {
  var header = ['判定', '生徒ID', '氏名', '支払方法', '今月合計', '前月合計', '差額', '今月の内訳（' + month + '）', '前月の内訳（' + prevMonth + '）'];
  var rows = check.map(function (c) { return [c.status, c.sid, c.name, c.pay, c.cur, c.prev, c.diff, c.detail, c.prevDetail]; });
  rows.push(['', '', '合計', '', sum_(check, 'cur'), sum_(check, 'prev'), sum_(check, 'cur') - sum_(check, 'prev'), '', '']);
  var sh = writeSheet_(S.BILL_CHECK, header, rows);
  var colors = { '新規': '#d9ead3', '請求なし': '#f4cccc', '変更': '#fff2cc', '同じ': null };
  var bg = rows.map(function (r) { var c = colors[r[0]] || null; return header.map(function () { return c; }); });
  if (bg.length) sh.getRange(2, 1, bg.length, header.length).setBackgrounds(bg);
  formatMoney_(sh, [5, 6, 7], rows.length);
}

function reconcileAndWrite_(month) {
  var ctx = loadContext_();
  var bills = readBillsForMonth_(month);
  var rec = reconcile(ctx, bills, readPayments_(ctx), month);
  var header = ['状態', '生徒ID', '氏名', '支払方法', 'NSS番号', '請求額', '入金額', '差額', '最終入金日', '入金方法'];
  var rows = rec.rows.map(function (r) { return [r.status, r.sid, r.name, r.pay, r.nss, r.billed, r.paid, r.diff, r.last, r.methods]; });
  rows.push(['', '', '合計', '', '', sum_(rec.rows, 'billed'), sum_(rec.rows, 'paid'), sum_(rec.rows, 'diff'), '', '']);
  var sh = writeSheet_(S.RECON, header, rows);
  var colors = { '未入金': '#f4cccc', '一部入金': '#fce5cd', '過入金': '#fff2cc', '請求なし入金': '#fff2cc' };
  var bg = rows.map(function (r) { var c = colors[r[0]] || null; return header.map(function () { return c; }); });
  if (bg.length) sh.getRange(2, 1, bg.length, header.length).setBackgrounds(bg);
  formatMoney_(sh, [6, 7, 8], rows.length);
  sh.getRange(2, 9, Math.max(rows.length, 1), 1).setNumberFormat('yyyy/mm/dd');
  setProp_('RECON_STATUS', month + ' 未入金' + rec.counts['未入金'] + '名 / 一部' + rec.counts['一部入金'] + '名 / 過入金' + rec.counts['過入金'] + '名');
  return rec;
}

function writeSummary_(ctx, closeMonth, ledgerRows, bills, recon) {
  var divisions = uniq_(ctx.grades.map(function (g) { return g.division; }).filter(function (d) { return d && d !== '卒業'; }));
  var pivot = function (rows, keyFn, amountKey) {
    var keys = [], m = {};
    rows.forEach(function (r) {
      var k = keyFn(r);
      if (!(k in m)) { m[k] = {}; keys.push(k); }
      var d = r.division || '（不明）';
      m[k][d] = (m[k][d] || 0) + (Number(r[amountKey]) || 0);
    });
    keys.sort();
    var cols = divisions.slice();
    rows.forEach(function (r) { var d = r.division || '（不明）'; if (cols.indexOf(d) < 0) cols.push(d); });
    var out = keys.map(function (k) {
      var vals = cols.map(function (d) { return m[k][d] || 0; });
      return [k].concat(vals, [vals.reduce(function (a, b) { return a + b; }, 0)]);
    });
    var tot = cols.map(function (d) { return keys.reduce(function (a, k) { return a + (m[k][d] || 0); }, 0); });
    out.push(['合計'].concat(tot, [tot.reduce(function (a, b) { return a + b; }, 0)]));
    return { header: ['勘定科目'].concat(cols, ['合計']), rows: out };
  };
  var acct = function (r) { return r.account || r.item || '（不明）'; };
  var a = pivot(ledgerRows, acct, 'amount');
  var b = pivot(bills, acct, 'amount');
  var methods = {};
  ledgerRows.forEach(function (r) { var k = (r.method || '') + (r.bank ? '（' + r.bank + '）' : ''); methods[k] = (methods[k] || 0) + r.amount; });
  var width = Math.max(a.header.length, b.header.length, 4);
  var padRow = function (r) { r = r.slice(); while (r.length < width) r.push(''); return r; };
  var data = [];
  data.push(padRow(['■ 入金実績（入金日が ' + closeMonth + ' のもの）']));
  data.push(padRow(a.header));
  a.rows.forEach(function (r) { data.push(padRow(r)); });
  data.push(padRow([]));
  data.push(padRow(['■ 入金方法別']));
  Object.keys(methods).forEach(function (k) { data.push(padRow([k, methods[k]])); });
  data.push(padRow([]));
  data.push(padRow(['■ 請求予定（請求月 ' + ctx.targetMonth + '）']));
  data.push(padRow(b.header));
  b.rows.forEach(function (r) { data.push(padRow(r)); });
  data.push(padRow([]));
  data.push(padRow(['■ 入金照合（請求月 ' + ctx.targetMonth + '）']));
  Object.keys(recon.counts).forEach(function (k) { data.push(padRow([k, recon.counts[k] + '名'])); });
  var sh = sheet_(S.SUMMARY);
  sh.clearContents();
  sh.clearFormats();
  sh.getRange(1, 1, data.length, width).setValues(data);
  sh.getRange(1, 2, data.length, width - 1).setNumberFormat('#,##0;[Red]-#,##0');
  data.forEach(function (r, i) { if (String(r[0]).indexOf('■') === 0) sh.getRange(i + 1, 1).setFontWeight('bold'); });
}

function writeStudentCounts_(ctx) {
  var fy = fiscalYear(ctx, ctx.targetMonth || monthKey(new Date()));
  var t = studentCounts(ctx, fy);
  var sh = writeSheet_(S.COUNTS, t.header, t.rows);
  t.rows.forEach(function (r, i) { if (/計$|^合計$/.test(r[0])) sh.getRange(i + 2, 1, 1, t.header.length).setFontWeight('bold').setBackground('#f3f3f3'); });
  sh.getRange(1, t.header.length + 2).setValue(fy + '年度（' + fmtNow_('yyyy/MM/dd HH:mm') + ' 更新）');
}

function formatMoney_(sh, cols, n) {
  cols.forEach(function (c) { sh.getRange(2, c, Math.max(n, 1), 1).setNumberFormat('#,##0;[Red]-#,##0'); });
}

/** 生徒マスタの「現在の学年」「学年区分」を対象請求月の時点で更新 */
function refreshStudentGrades_(ctx) {
  ctx = ctx || loadContext_();
  var sh = ss_().getSheetByName(S.STUDENTS);
  if (!sh) return;
  var v = sh.getDataRange().getValues();
  if (v.length < 2) return;
  var h = v[0].map(function (x) { return String(x).trim(); });
  var cG = h.indexOf('現在の学年'), cD = h.indexOf('学年区分');
  if (cG < 0 || cD < 0) return;
  var month = ctx.targetMonth || monthKey(new Date());
  var byRow = {};
  ctx.students.forEach(function (s) { byRow[s.row] = s; });
  var g = [], d = [];
  for (var i = 1; i < v.length; i++) {
    var st = byRow[i + 1];
    if (st && st.baseGrade !== null) {
      var gr = gradeOf(ctx, st, month);
      g.push([gr.name]); d.push([gr.division]);
    } else { g.push(['']); d.push(['']); }
  }
  sh.getRange(2, cG + 1, g.length, 1).setValues(g);
  sh.getRange(2, cD + 1, d.length, 1).setValues(d);
}

function assignMissingStudentIds_(sh) {
  var v = sh.getDataRange().getValues();
  var h = v[0].map(function (x) { return String(x).trim(); });
  var cI = h.indexOf('生徒ID'), cN = h.indexOf('氏名'), cY = h.indexOf('基準年度'), cP = h.indexOf('支払方法');
  if (cI < 0 || cN < 0) return;
  var max = 0;
  for (var i = 1; i < v.length; i++) {
    var m = nfkc(v[i][cI]).match(/^S(\d+)$/);
    if (m) max = Math.max(max, Number(m[1]));
  }
  var fy = fiscalYear({ settings: readSettings_() }, monthKey(readSettings_()['対象請求月']) || monthKey(new Date()));
  for (var r = 1; r < v.length; r++) {
    if (nfkc(v[r][cN]) && !nfkc(v[r][cI])) {
      max++;
      sh.getRange(r + 1, cI + 1).setNumberFormat('@').setValue('S' + max);
      if (cY >= 0 && v[r][cY] === '') sh.getRange(r + 1, cY + 1).setValue(fy);
      if (cP >= 0 && v[r][cP] === '') sh.getRange(r + 1, cP + 1).setValue('NSS');
    }
  }
}

// ───────────────────────── 入力チェック・履歴・UI ─────────────────────────

function runValidation_(ctx) {
  var errs = validate(ctx);
  var rows = errs.map(function (e) { return [e.level, e.sheet, e.row, e.msg]; });
  var sh = writeSheet_(S.CHECK, HEAD[S.CHECK], rows.length ? rows : [['', '', '', '問題はありません（' + fmtNow_('yyyy/MM/dd HH:mm') + '）']]);
  var nErr = errs.filter(function (e) { return e.level === 'エラー'; }).length;
  var nWarn = errs.length - nErr;
  if (rows.length) {
    sh.getRange(2, 1, rows.length, 4).setBackgrounds(rows.map(function (r) { var c = r[0] === 'エラー' ? '#f4cccc' : '#fff2cc'; return [c, c, c, c]; }));
  }
  if (nErr) {
    activate_(S.CHECK);
    alert_('入力に ' + nErr + '件のエラーがあるため、処理を止めました。\n「入力チェック」シートの赤い行を直してから、もう一度実行してください。' +
      (nWarn ? '\n（注意 ' + nWarn + '件もあります）' : ''));
    return false;
  }
  if (nWarn && !confirm_('入力に「注意」が ' + nWarn + '件あります（「入力チェック」シート参照）。\nこのまま進めますか？')) {
    activate_(S.CHECK);
    return false;
  }
  return true;
}

function isConfirmed_(month) {
  return readTable_(S.LOG).some(function (r) { return r['処理'] === '請求確定' && monthKey(r['対象月']) === month; });
}

function log_(what, month, detail) {
  var sh = sheet_(S.LOG);
  if (sh.getLastRow() === 0) { sh.getRange(1, 1, 1, HEAD[S.LOG].length).setValues([HEAD[S.LOG]]); styleHeader_(sh, HEAD[S.LOG].length); }
  var user = '';
  try { user = Session.getActiveUser().getEmail(); } catch (e) { user = ''; }
  sh.getRange(sh.getLastRow() + 1, 1, 1, 5).setNumberFormats([['yyyy/mm/dd hh:mm', '@', '@', '@', '@']])
    .setValues([[new Date(), what, month || '', detail, user]]);
}

function updateHome_() {
  var ctx = { settings: readSettings_() };
  var month = monthKey(ctx.settings['対象請求月']) || '';
  var logs = readTable_(S.LOG);
  var lastOf = function (what) {
    var r = logs.filter(function (l) { return l['処理'] === what && monthKey(l['対象月']) === month; }).pop();
    return r ? Utilities.formatDate(new Date(r['日時']), ss_().getSpreadsheetTimeZone(), 'MM/dd HH:mm') + '  ' + r['内容'] : '未実施';
  };
  var sh = sheet_(S.HOME);
  var data = [
    ['🏫 塾 請求・入金管理', ''],
    ['', ''],
    ['対象請求月', month],
    ['', ''],
    ['毎月の手順（上のメニュー「🏫 塾請求」から）', '状況'],
    ['① 請求を作成 → 「請求チェック」で色の付いた行だけ確認', lastOf('請求作成')],
    ['② 請求を確定してNSSデータを出力 → CSVをNSSへ送る', lastOf('請求確定')],
    ['③ NSSの振替結果を「NSS結果貼付」に貼り、NSS結果を取り込む', lastOf('NSS取込')],
    ['　 現金・振込の入金は「入金」シートかスマホのフォームで登録', ''],
    ['④ 入金照合を更新 → 赤い行（未入金）に連絡', String(getProp_('RECON_STATUS') || '未実施')],
    ['⑤ 月次締め → 会計明細・月次集計・生徒数推移ができる', lastOf('月次締め')],
    ['最後に「対象月を翌月へ進める」', ''],
    ['', ''],
    ['変更があったとき（この4つの表だけ触ればよい）', ''],
    ['入塾・退塾・休塾・支払方法', '→「生徒マスタ」に1行（生徒IDは自動で付く）'],
    ['コース・コマ数の変更', '→「契約」の古い行に終了月を入れ、新しい行を追加'],
    ['割引・特待・兄弟割', '→「割引」に1行（期間を入れれば自動で終わる）'],
    ['その月だけの請求・差額・返金', '→「臨時請求」に1行（返金はマイナス。現金で集める分は支払方法=現金）'],
    ['', ''],
    ['白いタブ＝入力するシート ／ 灰色のタブ＝自動で作られるシート（手で直さない）', '']
  ];
  sh.clearContents();
  sh.getRange(1, 1, data.length, 2).setValues(data);
  sh.getRange(1, 1).setFontSize(16).setFontWeight('bold');
  sh.getRange(3, 1, 1, 2).setFontSize(13).setFontWeight('bold');
  sh.getRange(5, 1, 1, 2).setFontWeight('bold').setBackground('#e8eef7');
  sh.getRange(14, 1, 1, 2).setFontWeight('bold').setBackground('#e8eef7');
  sh.setColumnWidth(1, 470);
  sh.setColumnWidth(2, 520);
}

function withLock_(fn) {
  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) return alert_('ほかの人が処理を実行中です。少し待ってからもう一度実行してください。');
  try { fn(); } catch (e) {
    alert_('エラーが起きました：' + e.message + '\n\n入力内容を確認してもう一度実行してください。解決しない場合はこの画面の内容を管理者に伝えてください。');
    throw e;
  } finally { lock.releaseLock(); }
}

function setProp_(k, v) { try { PropertiesService.getDocumentProperties().setProperty(k, v); } catch (e) { /* 表示用なので失敗しても続ける */ } }
function getProp_(k) { try { return PropertiesService.getDocumentProperties().getProperty(k); } catch (e) { return null; } }

function alert_(msg) { SpreadsheetApp.getUi().alert(msg); }
function confirm_(msg) {
  var ui = SpreadsheetApp.getUi();
  return ui.alert(msg, ui.ButtonSet.YES_NO) === ui.Button.YES;
}
function activate_(name) { var sh = ss_().getSheetByName(name); if (sh) sh.activate(); }
function fmtNow_(f) { return Utilities.formatDate(new Date(), ss_().getSpreadsheetTimeZone(), f); }

function saveCsv_(fileName, csv, charset, folderId) {
  var cs = nfkc(charset) || 'Shift_JIS';
  var blob = Utilities.newBlob('', 'text/csv', fileName).setDataFromString(csv, cs === 'UTF-8' ? 'UTF-8' : 'Shift_JIS');
  var folder = folderId ? DriveApp.getFolderById(nfkc(folderId)) : DriveApp.getRootFolder();
  return folder.createFile(blob).getUrl();
}

// ───────────────────────── 初期設定 ─────────────────────────

function menuSetup() {
  var ss = ss_();
  // 設定シート
  var st = sheet_(S.SETTINGS);
  if (st.getLastRow() === 0) st.getRange(1, 1, 1, 3).setValues([['項目', '値', '説明']]);
  var cur = readSettings_();
  SETTING_ROWS.forEach(function (r) { if (!(r[0] in cur)) st.appendRow(r); });
  if (!monthKey(readSettings_()['対象請求月'])) setSetting_('対象請求月', monthKey(new Date()));
  st.getRange(1, 2, st.getLastRow(), 1).setNumberFormat('@');
  styleHeader_(st, 3);
  // 入力シートの見出しを揃える（足りない列は右に追加）
  [S.STUDENTS, S.GRADES, S.ITEMS, S.PRICES, S.CONTRACTS, S.DISCOUNTS, S.EXTRAS, S.PAYMENTS].forEach(function (name) {
    var sh = sheet_(name);
    var h = sh.getLastRow() ? sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(function (x) { return String(x).trim(); }) : [];
    var need = HEAD[name].filter(function (c) { return h.indexOf(c) < 0; });
    if (need.length) {
      var start = h.filter(String).length + 1;
      sh.getRange(1, start, 1, need.length).setValues([need]);
    }
    var width = sh.getLastColumn();
    styleHeader_(sh, width);
    var actual = sh.getRange(1, 1, 1, width).getValues()[0].map(function (x) { return String(x).trim(); });
    formatColumns_(sh, actual, Math.max(sh.getMaxRows() - 1, 2));
  });
  sheet_(S.NSS_RESULT);
  // 選択肢（プルダウン）用の列を数式で作る
  setChoiceFormula_(S.STUDENTS, '生徒ID', '氏名');
  setChoiceFormula_(S.ITEMS, '明細NO', '勘定詳細');
  setChoiceFormula_(S.PRICES, '料金コード', '名称');
  applyValidations_();
  // タブの色と保護（自動シートは警告のみ）
  INPUT_SHEETS.forEach(function (n) { var sh = ss.getSheetByName(n); if (sh) sh.setTabColor(null); });
  AUTO_SHEETS.forEach(function (n) {
    var sh = sheet_(n);
    sh.setTabColor('#999999');
    var ps = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    if (!ps.length) sh.protect().setDescription('自動で作られるシートです').setWarningOnly(true);
  });
  if (!sheet_(S.LOG).getLastRow()) { sheet_(S.LOG).getRange(1, 1, 1, 5).setValues([HEAD[S.LOG]]); styleHeader_(sheet_(S.LOG), 5); }
  refreshStudentGrades_();
  updateHome_();
  // シートの並び順
  [S.HOME, S.SETTINGS, S.STUDENTS, S.CONTRACTS, S.DISCOUNTS, S.EXTRAS, S.PAYMENTS, S.NSS_RESULT, S.BILL_CHECK, S.BILLS, S.NSS_OUT,
    S.RECON, S.LEDGER, S.SUMMARY, S.COUNTS, S.CHECK, S.LOG, S.PRICES, S.ITEMS, S.GRADES, S.NOTES].forEach(function (n, i) {
    var sh = ss.getSheetByName(n);
    if (sh) { ss.setActiveSheet(sh); ss.moveActiveSheet(i + 1); }
  });
  activate_(S.HOME);
  log_('初期設定', '', 'シート・選択肢・保護を設定');
  alert_('初期設定が終わりました。\n\n上のメニュー「🏫 塾請求」から操作します。まず「入力チェックだけ行う」で移行したデータを確認してください。');
}

function setChoiceFormula_(name, idCol, nameCol) {
  var sh = sheet_(name);
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (x) { return String(x).trim(); });
  var c = h.indexOf('選択用'), a = h.indexOf(idCol), b = h.indexOf(nameCol);
  if (c < 0 || a < 0 || b < 0) return;
  var L = function (i) { var s = '', n = i + 1; while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  if (c + 2 <= sh.getMaxRows()) sh.getRange(2, c + 1, sh.getMaxRows() - 1, 1).clearContent();
  sh.getRange(1, c + 1).setFormula('={"選択用";ARRAYFORMULA(IF(' + L(a) + '2:' + L(a) + '="","",' + L(a) + '2:' + L(a) + '&" "&' + L(b) + '2:' + L(b) + '))}');
}

function applyValidations_() {
  var colRange = function (name, header) {
    var sh = sheet_(name);
    var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(function (x) { return String(x).trim(); });
    var c = h.indexOf(header);
    return c < 0 ? null : sh.getRange(2, c + 1, Math.max(sh.getMaxRows() - 1, 1), 1);
  };
  var fromRange = function (src, strict) {
    return SpreadsheetApp.newDataValidation().requireValueInRange(src, true).setAllowInvalid(!strict).build();
  };
  var list = function (vals, strict) {
    return SpreadsheetApp.newDataValidation().requireValueInList(vals, true).setAllowInvalid(!strict).build();
  };
  var studentSrc = colRange(S.STUDENTS, '選択用');
  var itemSrc = colRange(S.ITEMS, '選択用');
  var priceSrc = colRange(S.PRICES, '選択用');
  var set = function (sheetName, header, rule) { var r = colRange(sheetName, header); if (r && rule) r.setDataValidation(rule); };
  [S.CONTRACTS, S.DISCOUNTS, S.EXTRAS, S.PAYMENTS].forEach(function (n) { if (studentSrc) set(n, '生徒', fromRange(studentSrc, true)); });
  [[S.CONTRACTS, '科目'], [S.EXTRAS, '科目'], [S.DISCOUNTS, '計上科目'], [S.PRICES, '科目']].forEach(function (p) { if (itemSrc) set(p[0], p[1], fromRange(itemSrc, true)); });
  if (priceSrc) set(S.CONTRACTS, '料金コード', fromRange(priceSrc, true));
  // 入金の科目は「（その月の請求全額）」も選べるようにするため、警告のみ
  if (itemSrc) set(S.PAYMENTS, '科目', fromRange(itemSrc, false));
  set(S.STUDENTS, '支払方法', list(PAY_METHODS, true));
  set(S.CONTRACTS, '支払方法', list(LINE_PAY, true));
  set(S.EXTRAS, '支払方法', list(LINE_PAY, true));
  set(S.PAYMENTS, '入金方法', list(IN_METHODS, true));
  set(S.DISCOUNTS, '方法', list(DISC_METHODS, true));
  set(S.DISCOUNTS, '対象', list(DISC_TARGETS, false));
  set(S.ITEMS, '割引区分', list(DISC_TARGETS.slice(1), false));
}

// ───────────────────────── 資料を集めるフォルダ ─────────────────────────

var REQUEST_ROOT = ['塾請求システム', '提出書類'];
var REQUEST_FOLDERS = [
  '01_NSS_請求データの説明書', '02_NSS_結果データの説明書', '03_NSS_締切日と引落日', '04_NSS_送信画面の説明書',
  '05_NSS_お客様番号一覧（取扱注意）', '06_月謝の料金表', '07_割引のきまり', '08_毎年の請求カレンダー',
  '09_スクマネの生徒一覧', '10_申込書', '11_税理士に出す形', '12_銀行の入金明細（取扱注意）'
];

function getOrCreateFolder_(parent, name) {
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

/** 資料提出用のフォルダを（なければ）作り、指定した人を編集者として共有する。作り直しても重複しない */
function createRequestFolders(email) {
  var f = DriveApp.getRootFolder();
  REQUEST_ROOT.forEach(function (n) { f = getOrCreateFolder_(f, n); });
  var created = REQUEST_FOLDERS.map(function (n) { return getOrCreateFolder_(f, n); });
  if (email) f.addEditor(email);
  return { url: f.getUrl(), count: created.length };
}

function menuCreateRequestFolders() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('資料を集めるフォルダを作ります',
    '資料を入れてもらう人のメールアドレス（Googleアカウント）を入れてください。\n空欄のままOKを押すと、共有せずにフォルダだけ作ります。', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var email = nfkc(res.getResponseText());
  if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return alert_('メールアドレスの形が正しくありません: ' + email);
  var r = createRequestFolders(email);
  log_('資料フォルダ', '', r.count + 'フォルダ ' + r.url + (email ? ' 共有済み' : ''));
  alert_('マイドライブ > ' + REQUEST_ROOT.join(' > ') + ' に、番号付きのフォルダを' + r.count + '個用意しました。\n' +
    (email ? email + ' さんを編集者として共有しました（相手にGoogleからお知らせメールが届きます）。\n' : '') +
    '\n依頼書の「フォルダのリンク」欄に、次のURLを書いて渡してください:\n' + r.url);
}

// ───────────────────────── スマホ用 入金フォーム ─────────────────────────

var FORM_TITLES = { date: '入金日', student: '生徒', month: '請求月', item: '科目', amount: '金額（円）', method: '入金方法', note: '備考' };

function menuSetupForm() {
  var ctx = loadContext_();
  var props = PropertiesService.getDocumentProperties();
  var id = props.getProperty('CASH_FORM_ID');
  var form = null;
  if (id) { try { form = FormApp.openById(id); } catch (e) { form = null; } }
  var created = false;
  if (!form) {
    form = FormApp.create('入金登録（現金・振込）');
    form.setDescription('現金・振込で受け取ったお金を登録します。送信すると請求管理シートの「入金」に自動で入ります。');
    form.addDateItem().setTitle(FORM_TITLES.date).setRequired(true);
    form.addListItem().setTitle(FORM_TITLES.student).setRequired(true);
    form.addListItem().setTitle(FORM_TITLES.month).setRequired(true);
    form.addListItem().setTitle(FORM_TITLES.item).setRequired(true);
    form.addTextItem().setTitle(FORM_TITLES.amount).setRequired(true)
      .setValidation(FormApp.createTextValidation().requireNumber().setHelpText('数字だけで入れてください').build());
    form.addMultipleChoiceItem().setTitle(FORM_TITLES.method).setChoiceValues(['現金', '振込', '返金']).setRequired(true);
    form.addParagraphTextItem().setTitle(FORM_TITLES.note);
    props.setProperty('CASH_FORM_ID', form.getId());
    ScriptApp.newTrigger('onCashFormSubmit').forForm(form).onFormSubmit().create();
    created = true;
  }
  refreshFormChoices_(ctx, form);
  log_('フォーム', '', (created ? '作成 ' : '選択肢を更新 ') + form.getPublishedUrl());
  alert_((created ? '入金フォームを作りました。' : '入金フォームの選択肢（生徒・月）を最新にしました。') +
    '\n\nスマホで開くURL（ブックマークしてください）:\n' + form.getPublishedUrl() +
    '\n\n※ 生徒が増えたら、このメニューをもう一度実行すると選択肢が更新されます。');
}

function refreshFormChoices_(ctx, form) {
  var month = ctx.targetMonth || monthKey(new Date());
  var students = ctx.students.filter(function (s) { return s.id && (isActive(s, month) || isActive(s, addMonths(month, -1))); })
    .map(function (s) { return s.id + ' ' + s.name; });
  var months = [addMonths(month, -2), addMonths(month, -1), month, addMonths(month, 1)];
  var items = [LUMP].concat(ctx.items.map(function (i) { return i.item + ' ' + (i.detail || i.account); }));
  form.getItems().forEach(function (it) {
    var t = it.getTitle();
    if (t === FORM_TITLES.student) it.asListItem().setChoiceValues(students.length ? students : ['（生徒なし）']);
    if (t === FORM_TITLES.month) it.asListItem().setChoiceValues(months);
    if (t === FORM_TITLES.item) it.asListItem().setChoiceValues(items);
  });
}

/** フォーム送信 → 入金シートへ（インストール型トリガー） */
function onCashFormSubmit(e) {
  var lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    var ans = {};
    e.response.getItemResponses().forEach(function (r) { ans[r.getItem().getTitle()] = r.getResponse(); });
    var method = ans[FORM_TITLES.method] || '現金';
    var amount = num(ans[FORM_TITLES.amount]) || 0;
    if (method === '返金' && amount > 0) amount = -amount;
    var item = ans[FORM_TITLES.item] === LUMP ? LUMP : idOf(ans[FORM_TITLES.item]);
    var row = [toDate_(ans[FORM_TITLES.date]) || new Date(), ans[FORM_TITLES.month], ans[FORM_TITLES.student], item, amount, method, '',
      ans[FORM_TITLES.note] || '', 'フォーム', new Date()];
    appendRows_(S.PAYMENTS, [row]);
  } finally { lock.releaseLock(); }
}

// ───────────────────────── 資料あつめナビ（資料を集める担当者用の案内画面） ─────────────────────────
//
// 本体PCのブラウザで開く画面（Webアプリ）。質問に答え、ファイルのパスを貼り付けて選ぶだけで、
// 決められたフォルダにファイルが入り、進み具合が「資料あつめ」シートに記録される。
// ・Webアプリは「自分（管理者）として実行」で公開する → 担当者はGoogleの承認画面を見ずに使える
// ・合言葉（管理者が決める）を知っている人だけが使える
// ・クライアントから呼べるのは名前が「navi」で始まり「_」で終わらない関数だけ

var NAVI_SHEET = '資料あつめ';
var NAVI_HEAD = ['No', '資料', '入れる所', '状態', 'ファイル', '回答', '更新日時', '回答データ'];
var NAVI_STATUS = ['未着手', '入れた', 'ない', 'わからない', 'あとで', '電話した'];
var NAVI_MAX_BYTES = 30 * 1024 * 1024;
var NAVI_EXT = ['pdf', 'jpg', 'jpeg', 'png', 'heic', 'heif', 'gif', 'webp', 'xlsx', 'xls', 'xlsm', 'csv', 'txt', 'doc', 'docx', 'zip', 'tsv'];

/** 画面の中身（ここを直せば画面の文言が変わる） */
var NAVI_DOCS = [
  { no: '00', title: 'NSSに電話する', kind: 'call',
    what: 'NSS（日本システム収納）は、保護者の口座から月謝を引き落としてくれる会社です。電話1回で、01〜05の資料をまとめて頼めます。',
    questions: [
      { key: 'school', label: '塾の名前', type: 'text', setting: '塾名' },
      { key: 'nssTel', label: 'NSSの電話番号', type: 'text', setting: 'NSS電話番号', hint: '契約書やNSSからの書類に書いてあります' },
      { key: 'nssCode', label: '塾の委託者コード（団体コード）', type: 'text', setting: 'NSS委託者コード', hint: '電話で聞かれたら答える番号です。わからなければ電話で聞いてください' },
      { key: 'nssPerson', label: 'NSSで話した人の名前', type: 'text' },
      { key: 'callDate', label: '電話した日', type: 'date' },
      { key: 'arrive', label: '資料が届く予定の日', type: 'date' },
      { key: 'api', label: 'API（パソコンから自動で送るしくみ）はありましたか？', type: 'choice', choices: ['ある', 'ない', '聞けなかった'], setting: 'NSS API' }
    ] },
  { no: '01', title: '請求データの説明書と見本', from: 'NSS', where: 'NSSからメールで届きます（00の電話で頼んだもの）' },
  { no: '02', title: '振替結果データの説明書と見本（結果コードの一覧）', from: 'NSS', where: 'NSSからメールで届きます' },
  { no: '03', title: '締切日と引落日の一覧（来年1年分）', from: 'NSS', where: 'NSSからメールで届きます' },
  { no: '04', title: '送信画面（サイト・アプリ）の使い方の説明書', from: 'NSS', where: 'NSSからメールで届きます' },
  { no: '05', title: 'お客様番号の一覧', from: 'NSS', where: 'NSSからメールで届きます', sensitive: true },
  { no: '06', title: '月謝の料金表', from: '塾', what: '学年やコース、週何回かで月謝がいくらかわかる表', where: '保護者に配っている料金表・パンフレット・入塾案内でOK' },
  { no: '07', title: '割引のきまり', from: '塾', what: '兄弟割・一括で払う人の割引・紹介割引など、安くなる決まり', where: '入塾案内や規定の紙',
    table: ['割引の名前', 'どんなときに安くなる？', 'いくら安くなる？'], example: ['兄弟割', '兄弟で通っているとき、2人目', '月謝の5%、施設費が半分'] },
  { no: '08', title: '毎年の請求カレンダー', from: '塾', what: '夏期講習・冬期講習・テスト対策・模試・テキスト代を、何月にいくら請求するか', where: '年間予定表や講習の案内',
    table: ['請求するもの', '何月に？', 'だれに？', 'いくら？'], example: ['夏期講習', '7月', '申し込んだ人', '学年ごとに案内の金額'] },
  { no: '09', title: 'スクマネの生徒一覧（CSV）', from: '塾', what: 'スクマネ（生徒管理の画面）から取り出した生徒の一覧ファイル',
    where: 'スクマネの生徒一覧で「CSV出力」や「エクスポート」のボタンを押すと、パソコンの「ダウンロード」に保存されます。わからなければスクマネの問い合わせに「生徒一覧をCSVで出したい」と聞いてください' },
  { no: '10', title: '申込書（何も書いていない用紙）', from: '塾', what: '入塾申込書と講習申込書の、何も書いていない用紙', where: '紙ならスキャンするか、スマホで写真をとってパソコンに送ってください' },
  { no: '11', title: '税理士に出す形', from: '税理士', what: '毎月の売上を税理士さん（または会計ソフト）に渡すときの形',
    where: '税理士さんに「月謝の売上データを、どんな形で渡せばいいか、見本をください」と聞いてください',
    questions: [
      { key: 'taxOffice', label: '税理士事務所の名前', type: 'text' },
      { key: 'software', label: '使っている会計ソフト', type: 'choice', choices: ['freee', '弥生', 'マネーフォワード', '税理士さんにExcelで渡している', 'その他', 'わからない'] }
    ] },
  { no: '12', title: '銀行の入金明細（1か月分）', from: '銀行', what: '塾の銀行口座に、だれからいくら振り込まれたかの一覧', sensitive: true,
    where: 'ネットバンキングの「入出金明細」で「ダウンロード（CSV）」。ネットバンキングがなければ、通帳の1か月分のページを写真でOK',
    questions: [
      { key: 'bank', label: '銀行の名前', type: 'text' },
      { key: 'netbank', label: 'ネットバンキングはありますか？', type: 'choice', choices: ['ある', 'ない', 'わからない'] }
    ] }
];

function naviDoc_(no) {
  var d = NAVI_DOCS.filter(function (x) { return x.no === no; })[0];
  if (!d) throw new Error('資料の番号がちがいます: ' + no);
  return d;
}
function naviFolderName_(no) { return no === '00' ? null : REQUEST_FOLDERS[Number(no) - 1]; }

var naviCache_ = {};  // 1回の処理の中だけ使う（フォルダを何度も探さないため）
function naviFolder_(no) {
  if (!naviCache_.root) {
    var f = DriveApp.getRootFolder();
    REQUEST_ROOT.forEach(function (n) { f = getOrCreateFolder_(f, n); });
    naviCache_.root = f;
  }
  if (!no) return naviCache_.root;
  if (!naviCache_[no]) naviCache_[no] = getOrCreateFolder_(naviCache_.root, naviFolderName_(no));
  return naviCache_[no];
}

/** 合言葉の確認（10分に10回まちがえたら止める） */
function naviCheck_(pass) {
  var props = PropertiesService.getScriptProperties();
  var real = props.getProperty('NAVI_PASS');
  if (!real) throw new Error('まだ準備ができていません。管理者に「資料あつめナビの準備」をしてもらってください。');
  var cache = CacheService.getScriptCache();
  var miss = Number(cache.get('NAVI_MISS') || 0);
  if (miss >= 10) throw new Error('合言葉を何度もまちがえたため、10分間止めています。少し待ってからやり直してください。');
  if (nfkc(pass) !== real) {
    cache.put('NAVI_MISS', String(miss + 1), 600);
    throw new Error('合言葉がちがいます。もう一度入れてください。');
  }
}

function naviSheet_() {
  var sh = sheet_(NAVI_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, NAVI_HEAD.length).setValues([NAVI_HEAD]);
    var rows = NAVI_DOCS.map(function (d) { return [d.no, d.title, naviFolderName_(d.no) || '（電話）', '未着手', '', '', '', '{}']; });
    sh.getRange(2, 1, rows.length, NAVI_HEAD.length).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, NAVI_HEAD.length).setValues(rows);
    styleHeader_(sh, NAVI_HEAD.length);
  }
  return sh;
}

function naviReadRows_() {
  var v = naviSheet_().getDataRange().getValues();
  var out = {};
  for (var i = 1; i < v.length; i++) {
    var no = String(v[i][0]).padStart ? String(v[i][0]).padStart(2, '0') : String(v[i][0]);
    var data = {};
    try { data = JSON.parse(v[i][7] || '{}'); } catch (e) { data = {}; }
    out[no] = { row: i + 1, status: String(v[i][3] || '未着手'), data: data };
  }
  return out;
}

function naviWriteRow_(no, status, data, files) {
  var rows = naviReadRows_();
  var r = rows[no];
  if (!r) throw new Error('資料あつめシートに ' + no + ' の行がありません');
  var d = naviDoc_(no);
  var human = [];
  (d.questions || []).forEach(function (q) { if (data.answers && data.answers[q.key]) human.push(q.label + '：' + data.answers[q.key]); });
  if (data.memo) human.push('メモ：' + data.memo);
  if (data.table && data.table.length) human.push('表に' + data.table.length + '行入力');
  var fileText = (files || []).map(function (f) { return f.name; }).join('\n');
  var sh = naviSheet_();
  sh.getRange(r.row, 4, 1, 5).setNumberFormats([['@', '@', '@', 'yyyy/mm/dd hh:mm', '@']])
    .setValues([[status, fileText, human.join('\n'), new Date(), JSON.stringify(data)]]);
}

function naviFiles_(no) {
  if (no === '00') return [];
  var it = naviFolder_(no).getFiles();
  var out = [];
  while (it.hasNext()) { var f = it.next(); out.push({ name: f.getName(), url: f.getUrl() }); }
  out.sort(function (a, b) { return a.name < b.name ? -1 : 1; });
  return out;
}

function naviState_(no) {
  var rows = naviReadRows_();
  var d = naviDoc_(no);
  var r = rows[no] || { status: '未着手', data: {} };
  var files = naviFiles_(no);
  var status = r.status;
  if (files.length && (status === '未着手' || status === 'あとで')) status = '入れた';
  return { no: no, status: status, data: r.data, files: files, folder: naviFolderName_(no) };
}

/** 最初に呼ぶ：画面に必要な情報をすべて返す */
function naviLoad(pass) {
  naviCheck_(pass);
  var settings = readSettings_();
  var states = {};
  NAVI_DOCS.forEach(function (d) { states[d.no] = naviState_(d.no); });
  // 設定にある値を最初から入れておく（電話の質問）
  var call = states['00'];
  call.data.answers = call.data.answers || {};
  NAVI_DOCS[0].questions.forEach(function (q) {
    if (q.setting && !call.data.answers[q.key] && settings[q.setting]) call.data.answers[q.key] = String(settings[q.setting]);
  });
  return { docs: NAVI_DOCS, states: states, worker: getProp_('NAVI_WORKER') || '', root: REQUEST_ROOT.join(' > '),
    maxMB: NAVI_MAX_BYTES / 1024 / 1024, exts: NAVI_EXT };
}

/** 状態・回答・メモを保存する（patch に入っているものだけ更新） */
function naviSave(pass, no, patch) {
  naviCheck_(pass);
  var d = naviDoc_(no);
  var cur = naviState_(no);
  var data = cur.data || {};
  patch = patch || {};
  if (patch.answers) {
    data.answers = data.answers || {};
    (d.questions || []).forEach(function (q) {
      if (q.key in patch.answers) {
        var v = nfkc(patch.answers[q.key]).slice(0, 200);
        if (q.type === 'choice' && v && q.choices.indexOf(v) < 0) throw new Error('「' + q.label + '」の答えがちがいます');
        data.answers[q.key] = v;
        if (q.setting && v) setSetting_(q.setting, v);
      }
    });
  }
  if ('memo' in patch) data.memo = nfkc(patch.memo).slice(0, 500);
  if ('where' in patch) data.where = nfkc(patch.where).slice(0, 50);
  var status = patch.status || cur.status;
  if (NAVI_STATUS.indexOf(status) < 0) throw new Error('状態がちがいます: ' + status);
  if (patch.worker) setProp_('NAVI_WORKER', nfkc(patch.worker).slice(0, 30));
  naviWriteRow_(no, status, data, cur.files);
  return naviState_(no);
}

function naviUniqueName_(folder, name) {
  var base = name.replace(/\.[^.]*$/, ''), ext = (name.match(/\.[^.]*$/) || [''])[0];
  var candidate = name, n = 2;
  while (folder.getFilesByName(candidate).hasNext()) candidate = base + ' (' + (n++) + ')' + ext;
  return candidate;
}

function naviCheckFileName_(name) {
  name = nfkc(name).replace(/[\\/:*?"<>|]/g, '_');
  if (!name) throw new Error('ファイルの名前がありません');
  var ext = (name.match(/\.([^.]+)$/) || ['', ''])[1].toLowerCase();
  if (NAVI_EXT.indexOf(ext) < 0) {
    throw new Error('「' + name + '」は入れられない種類のファイルです。PDF・写真（JPG/PNG）・Excel・CSV・Word などを選んでください。');
  }
  return name;
}

/** パソコンのファイルを受け取ってフォルダに入れる（file = {name, type, data(base64)}） */
function naviUpload(pass, no, file) {
  naviCheck_(pass);
  if (no === '00') throw new Error('この手順ではファイルは入れません');
  var name = naviCheckFileName_(file && file.name);
  var bytes = Utilities.base64Decode(String(file.data || ''));
  if (!bytes.length) throw new Error('ファイルが空です（0バイト）。もう一度選んでください。');
  if (bytes.length > NAVI_MAX_BYTES) throw new Error('ファイルが大きすぎます（' + Math.round(bytes.length / 1048576) + 'MB）。30MBまでです。');
  var folder = naviFolder_(no);
  var saved = folder.createFile(Utilities.newBlob(bytes, file.type || 'application/octet-stream', naviUniqueName_(folder, name)));
  var st = naviState_(no);
  st.data.where = st.data.where || 'パソコン';
  naviWriteRow_(no, '入れた', st.data, naviFiles_(no));
  log_('資料あつめ', '', no + ' ' + saved.getName());
  return { name: saved.getName(), url: saved.getUrl(), state: naviState_(no) };
}

/** Googleドライブのリンクから、ファイルのコピーをフォルダに入れる */
function naviFromDrive(pass, no, link) {
  naviCheck_(pass);
  if (no === '00') throw new Error('この手順ではファイルは入れません');
  var s = nfkc(link);
  if (/\/folders\//.test(s)) throw new Error('これはフォルダのリンクです。フォルダを開いて、入れたいファイルのリンクをコピーしてください。');
  var m = s.match(/\/d\/([\w-]{20,})/) || s.match(/[?&]id=([\w-]{20,})/);
  if (!m) throw new Error('Googleドライブのファイルのリンクではないようです。ファイルを右クリック →「共有」→「リンクをコピー」で取ったリンクを貼ってください。');
  var src;
  try { src = DriveApp.getFileById(m[1]); } catch (e) {
    throw new Error('そのリンクのファイルを開けませんでした。ファイルの持ち主に「共有」してもらうか、一度パソコンにダウンロードしてから入れてください。');
  }
  var folder = naviFolder_(no);
  var copy = src.makeCopy(naviUniqueName_(folder, src.getName()), folder);
  var st = naviState_(no);
  st.data.where = 'Googleドライブ';
  naviWriteRow_(no, '入れた', st.data, naviFiles_(no));
  log_('資料あつめ', '', no + ' ' + copy.getName() + '（ドライブから）');
  return { name: copy.getName(), url: copy.getUrl(), state: naviState_(no) };
}

/** 資料がないとき、画面の表に書いた内容をCSV（Excelで開ける）にしてフォルダに入れる */
function naviSaveTable(pass, no, rows) {
  naviCheck_(pass);
  var d = naviDoc_(no);
  if (!d.table) throw new Error('この資料には表の入力はありません');
  var clean = (rows || []).map(function (r) { return d.table.map(function (_, i) { return nfkc(r[i]).slice(0, 200); }); })
    .filter(function (r) { return r.some(String); });
  if (!clean.length) throw new Error('表に何も書かれていません。1行以上書いてください。');
  var folder = naviFolder_(no);
  var name = naviUniqueName_(folder, d.title + '_画面で入力_' + fmtNow_('yyyyMMdd') + '.csv');
  folder.createFile(Utilities.newBlob('﻿' + toCsv([d.table].concat(clean)), 'text/csv', name));
  var st = naviState_(no);
  st.data.table = clean;
  st.data.where = '画面で入力';
  naviWriteRow_(no, '入れた', st.data, naviFiles_(no));
  return naviState_(no);
}

/** 終わり：まとめを返し、依頼した人にメールで知らせる */
function naviFinish(pass) {
  naviCheck_(pass);
  var lines = [], counts = {};
  NAVI_DOCS.forEach(function (d) {
    var st = naviState_(d.no);
    counts[st.status] = (counts[st.status] || 0) + 1;
    lines.push(d.no + ' ' + d.title + '：' + st.status + (st.files.length ? '（' + st.files.length + 'ファイル）' : '') + (st.data.memo ? ' メモ：' + st.data.memo : ''));
  });
  var to = nfkc(readSettings_()['資料あつめの連絡先'] || '');
  if (!to) { try { to = Session.getEffectiveUser().getEmail(); } catch (e) { to = ''; } }
  var worker = getProp_('NAVI_WORKER') || '担当者';
  var sent = false;
  if (to) {
    try {
      MailApp.sendEmail(to, '【資料あつめ】' + worker + 'さんが入力を終えました',
        worker + 'さんが資料あつめナビを最後まで進めました。\n\n' + lines.join('\n') +
        '\n\n「' + NAVI_SHEET + '」シートと、Googleドライブの ' + REQUEST_ROOT.join(' > ') + ' を確認してください。');
      sent = true;
    } catch (e) { sent = false; }
  }
  log_('資料あつめ完了', '', worker + ' ' + JSON.stringify(counts));
  return { lines: lines, counts: counts, sent: sent };
}

/** Webアプリとして開いたとき */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Navi').setTitle('資料あつめナビ')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** 管理者：スプレッドシートの中で開く（試すとき・本体PCがこのアカウントでログインしているとき） */
function menuOpenNavi() {
  var html = HtmlService.createHtmlOutputFromFile('Navi').setWidth(1100).setHeight(760);
  SpreadsheetApp.getUi().showModalDialog(html, '資料あつめナビ');
}

/** 管理者：合言葉・連絡先・フォルダ・資料あつめシートを準備する */
function menuPrepareNavi() {
  var ui = SpreadsheetApp.getUi();
  var p = ui.prompt('資料あつめナビの準備 (1/2)', '担当者に伝える「合言葉」を決めて入れてください（4文字以上。例：さくら2026）', ui.ButtonSet.OK_CANCEL);
  if (p.getSelectedButton() !== ui.Button.OK) return;
  var pass = nfkc(p.getResponseText());
  if (pass.length < 4) return alert_('合言葉は4文字以上にしてください。');
  var m = ui.prompt('資料あつめナビの準備 (2/2)', '担当者が終わったときに知らせるメールアドレス（空欄なら自分のアドレス）', ui.ButtonSet.OK_CANCEL);
  if (m.getSelectedButton() !== ui.Button.OK) return;
  var mail = nfkc(m.getResponseText());
  if (mail && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(mail)) return alert_('メールアドレスの形が正しくありません: ' + mail);
  var props = PropertiesService.getScriptProperties();
  props.setProperty('NAVI_PASS', pass);
  props.setProperty('SS_ID', ss_().getId());
  if (mail) setSetting_('資料あつめの連絡先', mail);
  createRequestFolders('');
  naviSheet_();
  var url = '';
  try { url = ScriptApp.getService().getUrl() || ''; } catch (e) { url = ''; }
  log_('資料あつめ準備', '', 'ナビの準備');
  alert_('準備ができました。合言葉：' + pass + '\n\n' +
    (url ? '担当者用のページ：\n' + url + '\n本体PCでこのページを開き、デスクトップにショートカットを作ってください。'
      : 'まだWebアプリとして公開されていません。導入手順書「9. 資料あつめナビ」のとおりに公開してください（1回だけ）。'));
}

// Node.js でのテスト用（Apps Script では無視される）
if (typeof module !== 'undefined') {
  module.exports = { buildBills: buildBills, compareBills: compareBills, aggregateNss: aggregateNss, parseNssResult: parseNssResult,
    applyNssResult: applyNssResult, createRequestFolders: createRequestFolders, REQUEST_FOLDERS: REQUEST_FOLDERS, NAVI_DOCS: NAVI_DOCS, reconcile: reconcile, buildLedger: buildLedger, studentCounts: studentCounts, validate: validate,
    monthKey: monthKey, addMonths: addMonths, parseMonthList: parseMonthList, gradeOf: gradeOf, toCsv: toCsv, num: num };
}
