// 使い方: TZ=Asia/Tokyo node test/run_tests.js <migrate.py の出力フォルダ>
// （migrate.py は個別ルール.json を --rules で渡して実行しておくこと。休会・講習割引のテストに使う）
// 旧Excelから移行したデータで、メニュー①〜⑤を順に実行し、旧ファイルの7月実績と一致するかを確かめる。
'use strict';
const fs = require('fs');
const path = require('path');
const assert = require('assert');
const { createEnv } = require('./gas_mock');

const outDir = process.argv[2];
if (!outDir) { console.error('使い方: node test/run_tests.js <出力フォルダ>'); process.exit(1); }
const migrated = JSON.parse(fs.readFileSync(path.join(outDir, 'migrated.json'), 'utf8'));
const oldReceipts = JSON.parse(fs.readFileSync(path.join(outDir, 'old_receipts.json'), 'utf8'));

// 生徒IDから「S101 氏名」の選択肢ラベルを作る（テストに氏名を書かないため）
const studentHeader = migrated['生徒マスタ'][0];
const labelOf = (id) => migrated['生徒マスタ'].find((r) => r[0] === id)[studentHeader.indexOf('選択用')];

let pass = 0, fail = 0;
function test(name, fn) {
  try { fn(); pass++; console.log('  ✔ ' + name); } catch (e) { fail++; console.log('  ✘ ' + name + '\n      ' + e.message.split('\n').join('\n      ')); }
}
const yen = (n) => n.toLocaleString('ja-JP') + '円';
const sumBy = (rows, keyFn, valFn) => rows.reduce((m, r) => { const k = keyFn(r); m[k] = (m[k] || 0) + valFn(r); return m; }, {});

// ───────── 1. 純粋関数の単体テスト ─────────
console.log('\n[1] 計算部品');
{
  const { context: g } = createEnv(migrated);
  test('年月の読み取り（日付・2025/7・2025年7月・全角）', () => {
    assert.strictEqual(g.monthKey(new Date(2025, 6, 17)), '2025-07');
    assert.strictEqual(g.monthKey('2025/7'), '2025-07');
    assert.strictEqual(g.monthKey('2025年7月'), '2025-07');
    assert.strictEqual(g.monthKey('２０２５－０７'), '2025-07');
    assert.strictEqual(g.monthKey('7月'), null);
  });
  test('月の加算（年またぎ）', () => {
    assert.strictEqual(g.addMonths('2025-12', 1), '2026-01');
    assert.strictEqual(g.addMonths('2025-01', -1), '2024-12');
    assert.strictEqual(g.addMonths('2025-04', 11), '2026-03');
  });
  test('請求する月の読み取り', () => {
    assert.deepStrictEqual(Array.from(g.parseMonthList('4,7,8')), [4, 7, 8]);
    assert.deepStrictEqual(Array.from(g.parseMonthList('４月、７月')), [4, 7]);
    assert.strictEqual(g.parseMonthList(''), null);
    assert.strictEqual(g.parseMonthList('13'), false);
  });
  test('金額の読み取り（カンマ・円・全角）', () => {
    assert.strictEqual(g.num('12,650円'), 12650);
    assert.strictEqual(g.num('１２６５０'), 12650);
    assert.strictEqual(g.num('-2,750'), -2750);
    assert.strictEqual(g.num(''), null);
  });
  test('CSVのエスケープ', () => {
    assert.strictEqual(g.toCsv([['a', 'b,c', 'd"e']]), 'a,"b,c","d""e"\r\n');
  });
}

// ───────── 2. 移行データで7月の請求を作る ─────────
console.log('\n[2] 2025-07 の請求作成（旧ファイルの7/4 NSS引落と比較）');
const env = createEnv(migrated);
const G = env.context;
G.menuSetup();
test('初期設定がエラーなく終わる', () => assert.ok(env.alerts.pop().includes('初期設定が終わりました')));

G.menuValidate();
const checkRows = env.sheets['入力チェック'].table();
const errors = checkRows.filter((r) => r['重要度'] === 'エラー');
test('移行データに入力エラーがない', () => assert.strictEqual(errors.length, 0, errors.map((e) => `${e['シート']} ${e['行']}行: ${e['内容']}`).join('\n')));
console.log('      （注意 ' + checkRows.filter((r) => r['重要度'] === '注意').length + '件）');
env.alerts.length = 0;

G.menuCreateBills();
const createMsg = env.alerts.pop() || '';
test('①請求を作成が完了する', () => assert.ok(createMsg.includes('請求を作成しました'), createMsg));
const bills = env.sheets['請求明細'].table();
const july = bills.filter((b) => b['請求月'] === '2025-07');
console.log('      請求明細 ' + july.length + '行 / 合計 ' + yen(july.reduce((a, b) => a + b['金額'], 0)));

// 旧ファイル 7/4 NSS 引落（振込結合シート）を生徒×科目で集計
const nssOld = oldReceipts.filter((r) => r.method === 'NSS');
const oldByStudent = sumBy(nssOld, (r) => r.sid, (r) => r.amount);
const oldByStudentItem = sumBy(nssOld, (r) => r.sid + '|' + r.item, (r) => r.amount);
const newNss = july.filter((b) => b['支払方法'] === 'NSS');
const newByStudent = sumBy(newNss, (b) => b['生徒ID'], (b) => b['金額']);
const newByStudentItem = sumBy(newNss, (b) => b['生徒ID'] + '|' + b['明細NO'], (b) => b['金額']);

test('NSS払いの全生徒で、生徒ごとの請求合計が旧ファイルの7/4引落と一致', () => {
  const ids = new Set([...Object.keys(oldByStudent), ...Object.keys(newByStudent)]);
  const diff = [...ids].filter((id) => (oldByStudent[id] || 0) !== (newByStudent[id] || 0))
    .map((id) => `${id}: 旧 ${oldByStudent[id] || 0} / 新 ${newByStudent[id] || 0}`);
  assert.strictEqual(diff.length, 0, diff.join('\n'));
});
test('科目別（明細NO別）でも一致', () => {
  const ids = new Set([...Object.keys(oldByStudentItem), ...Object.keys(newByStudentItem)]);
  const diff = [...ids].filter((k) => (oldByStudentItem[k] || 0) !== (newByStudentItem[k] || 0)).map((k) => `${k}: 旧 ${oldByStudentItem[k] || 0} / 新 ${newByStudentItem[k] || 0}`);
  assert.strictEqual(diff.length, 0, diff.join('\n'));
});
const oldTotal = nssOld.reduce((a, r) => a + r.amount, 0);
const newTotal = newNss.reduce((a, b) => a + b['金額'], 0);
console.log(`      NSS合計: 旧 ${yen(oldTotal)} / 新 ${yen(newTotal)}（${Object.keys(newByStudent).length}名）`);

test('退塾済み（S105 6月末）・休塾（S183 7〜8月、個別ルール）の生徒には請求しない', () => {
  assert.ok(!july.some((b) => b['生徒ID'] === 'S105'));
  assert.ok(!july.some((b) => b['生徒ID'] === 'S183'));
});
test('学年・学年区分が請求明細に入る', () => {
  const b = july.find((x) => x['生徒ID'] === 'S101');
  assert.strictEqual(b['学年'], '小5');
  assert.strictEqual(b['学年区分'], '小学');
});
test('請求チェック（前月比較）シートができる', () => assert.ok(env.sheets['請求チェック'].table().length > 40));

// ───────── 3. NSS出力 ─────────
console.log('\n[3] ② 請求確定・NSSデータ出力');
G.menuConfirmAndExport();
const exportMsg = env.alerts.pop() || '';
test('NSS CSVが出力される', () => {
  assert.ok(exportMsg.includes('確定しました'), exportMsg);
  assert.strictEqual(env.files.length, 1);
  assert.strictEqual(env.files[0].charset, 'Shift_JIS');
});
const nssOut = env.sheets['NSS出力'].table();
const oldByNss = sumBy(nssOld, (r) => String(r.nss), (r) => r.amount);
test('NSS番号（口座）ごとの金額が旧ファイルの7/4引落と一致（兄弟は合算）', () => {
  const got = Object.fromEntries(nssOut.map((r) => [String(r['NSS番号']), r['金額']]));
  const keys = new Set([...Object.keys(got), ...Object.keys(oldByNss)]);
  const diff = [...keys].filter((k) => got[k] !== oldByNss[k]).map((k) => `${k}: 旧 ${oldByNss[k]} / 新 ${got[k]}`);
  assert.strictEqual(diff.length, 0, diff.join('\n'));
});
console.log('      口座数 ' + nssOut.length + ' / CSV先頭: ' + env.files[0].data.split('\r\n').slice(0, 3).join(' ⏎ '));
test('確定済みの月を作り直すときは確認が出る', () => {
  G.menuCreateBills();
  assert.ok(env.alerts.some((a) => a.includes('すでに確定済み')));
  env.alerts.length = 0;
});

// ───────── 4. 入金照合（移行した7月の実入金で）─────────
console.log('\n[4] ④ 入金照合（旧ファイルの7月入金を移行済み）');
G.menuReconcile();
env.alerts.pop();
const recon = env.sheets['入金照合'].table().filter((r) => r['生徒ID']);
const st = (s) => recon.filter((r) => r['状態'] === s);
console.log('      ' + ['未入金', '一部入金', '過入金', '請求なし入金', '入金済'].map((s) => `${s} ${st(s).length}`).join(' / '));
test('NSS払いの生徒は全員「入金済」', () => {
  const bad = recon.filter((r) => r['支払方法'] === 'NSS' && r['状態'] !== '入金済');
  assert.strictEqual(bad.length, 0, bad.map((r) => `${r['氏名']} ${r['状態']} 請求${r['請求額']} 入金${r['入金額']}`).join('\n'));
});
st('未入金').concat(st('一部入金'), st('過入金'), st('請求なし入金')).forEach((r) =>
  console.log(`        ${r['状態']}: ${r['氏名']}（${r['支払方法']}）請求 ${yen(r['請求額'])} / 入金 ${yen(r['入金額'])}`));

// ───────── 5. 月次締め ─────────
console.log('\n[5] ⑤ 月次締め（会計明細）');
G.menuMonthlyClose();
const closeMsg = env.alerts.pop() || '';
const ledger = env.sheets['会計明細'].table();
const oldJulyTotal = oldReceipts.filter((r) => r.date && r.date.startsWith('2025-07')).reduce((a, r) => a + r.amount, 0);
const ledgerTotal = ledger.reduce((a, r) => a + r['収入金額'], 0);
test('会計明細の合計が旧ファイルの7月入金合計と一致', () => assert.strictEqual(ledgerTotal, oldJulyTotal, `旧 ${oldJulyTotal} / 新 ${ledgerTotal}`));
test('会計明細の全行に勘定科目が入る（内訳不明なし）', () => {
  const unk = ledger.filter((r) => !r['勘定科目'] || r['勘定科目'] === '（内訳不明）');
  assert.strictEqual(unk.length, 0, unk.map((r) => r['氏名'] + ' ' + r['収入金額']).join('\n'));
});
test('月次集計・生徒数推移ができる', () => {
  assert.ok(env.sheets['月次集計'].data.length > 10);
  const counts = env.sheets['生徒数推移'].table();
  const total = counts.find((r) => r['学年／月'] === '合計');
  assert.ok(total && total['7月'] > 40, JSON.stringify(total));
  console.log('      生徒数（7月）: ' + counts.filter((r) => / 計$/.test(r['学年／月'])).map((r) => r['学年／月'] + ' ' + r['7月']).join(' / ') + ' / 合計 ' + total['7月']);
});
console.log('      会計明細 ' + ledger.length + '行 / ' + yen(ledgerTotal) + '  ' + closeMsg.split('\n')[0]);

// ───────── 6. NSS結果の取り込み（新しい月のシナリオ）─────────
console.log('\n[6] 翌月（2025-08）: 請求作成 → NSS出力 → 振替結果の取込（1件不能）→ 照合 → 締め');
G.menuNextMonth();
env.alerts.length = 0;
G.menuCreateBills();
const augMsg = env.alerts.pop() || '';
const aug = env.sheets['請求明細'].table().filter((b) => b['請求月'] === '2025-08');
test('8月の請求ができ、7月分の履歴も残る', () => {
  assert.ok(augMsg.includes('請求を作成しました'), augMsg);
  assert.ok(aug.length > 0);
  assert.strictEqual(env.sheets['請求明細'].table().filter((b) => b['請求月'] === '2025-07').length, july.length);
});
test('8月休会（S180）・7〜8月休会（S183）は請求なし', () => {
  assert.ok(!aug.some((b) => b['生徒ID'] === 'S180'));
  assert.ok(!aug.some((b) => b['生徒ID'] === 'S183'));
});
test('前月比較で8月休会の生徒（S180）が「請求なし」になる', () => {
  const r = env.sheets['請求チェック'].table().find((x) => x['生徒ID'] === 'S180');
  assert.ok(r && r['判定'] === '請求なし', JSON.stringify(r));
});
G.menuConfirmAndExport();
env.alerts.pop();
const augOut = env.sheets['NSS出力'].table();
// NSSからの結果ファイルを模擬（最後の口座だけ「残高不足」）
const resultSheet = env.sheets['NSS結果貼付'];
resultSheet.clearContents();
resultSheet.set(1, 1, 'NSS番号'); resultSheet.set(1, 2, '氏名'); resultSheet.set(1, 3, '金額'); resultSheet.set(1, 4, '結果');
augOut.forEach((r, i) => {
  const last = i === augOut.length - 1;
  [String(r['NSS番号']).padStart(6, '0'), r['氏名'], r['金額'], last ? '1:残高不足' : '0'].forEach((v, j) => resultSheet.set(i + 2, j + 1, v));
});
G.context = G; // no-op
env.sheets['設定'].data.forEach((row) => { if (row[0] === 'NSS引落日') row[1] = '2025-08-04'; });
G.menuImportNssResult();
const impMsg = env.alerts.pop() || '';
test('NSS結果を取り込み、成功分が入金登録される（先頭0付きの番号も一致）', () => {
  assert.ok(impMsg.includes('振替不能: 1件'), impMsg);
  assert.ok(impMsg.includes('入金を登録: '), impMsg);
});
const recon8 = env.sheets['入金照合'].table().filter((r) => r['生徒ID']);
test('振替不能の口座の生徒が「未入金」になる', () => {
  const lastNames = String(augOut[augOut.length - 1]['氏名']).split('・');
  const un = recon8.filter((r) => r['状態'] === '未入金').map((r) => r['氏名']);
  lastNames.forEach((n) => assert.ok(un.includes(n), n + ' が未入金にない: ' + un.join(',')));
});
test('NSS払いのほかの生徒は「入金済」', () => {
  const lastNames = String(augOut[augOut.length - 1]['氏名']).split('・');
  const bad = recon8.filter((r) => r['支払方法'] === 'NSS' && r['状態'] !== '入金済' && !lastNames.includes(r['氏名']));
  assert.strictEqual(bad.length, 0, bad.map((r) => r['氏名'] + ' ' + r['状態']).join(','));
});
G.menuImportNssResult();
const dupMsg = env.alerts.pop() || '';
test('同じ結果を2回取り込んでも二重登録しない', () => assert.ok(dupMsg.includes('取込済みのため飛ばした'), dupMsg));

// 現金の入金（一括）と返金を手入力したとする
const pay = env.sheets['入金'];
const cashStudent = recon8.find((r) => r['状態'] === '未入金' && r['支払方法'] === '現金');
if (cashStudent) {
  const lastRow = pay.getLastRow();
  [new Date(2025, 7, 10), '2025-08', cashStudent['生徒ID'] + ' ' + cashStudent['氏名'], '（その月の請求全額）', cashStudent['請求額'], '現金', '', '', '手入力', ''].forEach((v, j) => pay.set(lastRow + 1, j + 1, v));
}
G.menuMonthlyClose();
env.alerts.pop();
const ledger8 = env.sheets['会計明細'].table().filter((r) => r['締め月'] === '2025-08');
test('8月の会計明細：NSS一括入金が請求明細の科目どおりに分かれる', () => {
  assert.ok(ledger8.length > augOut.length, ledger8.length + '行');
  assert.ok(ledger8.every((r) => r['勘定科目'] && r['勘定科目'] !== '（内訳不明）'), '内訳不明あり');
  const nssLedger = ledger8.filter((r) => r['入金方法'] === 'NSS').reduce((a, r) => a + r['収入金額'], 0);
  const expected = augOut.slice(0, -1).reduce((a, r) => a + r['金額'], 0);
  assert.strictEqual(nssLedger, expected);
});
test('7月の会計明細は残っている', () => assert.strictEqual(env.sheets['会計明細'].table().filter((r) => r['締め月'] === '2025-07').length, ledger.length));

// ───────── 7. ルールの動き（割引・契約変更・臨時請求・進級）─────────
console.log('\n[7] ルールの動き');
{
  const e2 = createEnv(migrated);
  const g = e2.context;
  g.menuSetup();
  const add = (sheet, row) => { const s = e2.sheets[sheet]; const r = s.getLastRow() + 1; row.forEach((v, j) => s.set(r, j + 1, v)); };
  // 講習を臨時請求 → 講習5%引きの生徒（S125、個別ルール）は割引行が付く
  add('臨時請求', ['2025-07', labelOf('S125'), '1006 夏期講習', 44000, '夏期講習']);
  // 契約変更：S112 が 7月から個別週3 55,000円
  const c = e2.sheets['契約'];
  const idx = c.data.findIndex((r) => String(r[0]).startsWith('S112') && String(r[1]).startsWith('1001'));
  c.data[idx][6] = '2025-06';
  add('契約', [labelOf('S112'), '1002 授業料個別', '', 55000, '', '2025-07', '', '', '個別週3']);
  // 返金（マイナスの臨時請求）
  add('臨時請求', ['2025-07', labelOf('S112'), '1002 授業料個別', -6600, '6月分差額調整（例）']);
  g.menuCreateBills();
  const b = e2.sheets['請求明細'].table();
  test('講習5%引きが自動で付く（44,000円 → -2,200円）', () => {
    const d = b.find((x) => x['生徒ID'] === 'S125' && x['根拠'] === '割引');
    assert.ok(d, '割引行がない');
    assert.strictEqual(d['金額'], -2200);
    assert.strictEqual(String(d['明細NO']), '1020');
  });
  test('一括納入特典（英検無料）は英検の請求がない月は何もしない', () => {
    assert.ok(!b.some((x) => x['生徒ID'] === 'S151' && x['根拠'] === '割引'));
  });
  test('契約の終了月・開始月で金額が切り替わる', () => {
    const t = b.filter((x) => x['生徒ID'] === 'S112' && x['根拠'] === '契約' && /^100[12]$/.test(String(x['明細NO'])));
    assert.deepStrictEqual(t.map((x) => x['金額']), [55000]);
  });
  test('臨時請求のマイナス（返金・相殺）が入る', () => {
    assert.ok(b.some((x) => x['生徒ID'] === 'S112' && x['金額'] === -6600));
  });
  test('4月に自動で進級（小6→中1、中3→高1）', () => {
    const ctx = g.loadContext_();
    const s = ctx.studentMap['S153']; // 小6
    assert.strictEqual(g.gradeOf(ctx, s, '2026-03').name, '小6');
    assert.strictEqual(g.gradeOf(ctx, s, '2026-04').name, '中1');
    const s3 = ctx.studentMap['S109']; // 中3
    assert.strictEqual(g.gradeOf(ctx, s3, '2026-04').name, '高1');
    assert.strictEqual(g.gradeOf(ctx, ctx.studentMap['S125'], '2026-04').name, '卒業');
  });
  test('入力ミスは処理を止めて知らせる（存在しない生徒・数字でない金額）', () => {
    add('契約', ['S999 だれか', '1001 授業料', '', 'abc', '', '', '', '', '']);
    e2.alerts.length = 0;
    g.menuCreateBills();
    assert.ok(e2.alerts.some((a) => a.includes('エラーがあるため、処理を止めました')), e2.alerts.join('\n'));
    const errs = e2.sheets['入力チェック'].table().filter((r) => r['重要度'] === 'エラー').map((r) => r['内容']);
    assert.ok(errs.some((x) => x.includes('生徒マスタにいません')) && errs.some((x) => x.includes('数字ではありません')), errs.join('\n'));
  });
}

// ───────── 8. 資料を集めるフォルダ ─────────
console.log('\n[8] 資料を集めるフォルダ');
{
  const e3 = createEnv(migrated, { promptText: 'staff@example.com' });
  e3.context.menuCreateRequestFolders();
  e3.context.menuCreateRequestFolders(); // 2回押しても重複しない
  const top = e3.root.children.filter((c) => c.name === '塾請求システム');
  test('塾請求システム > 提出書類 の下に12個のフォルダができ、2回押しても増えない', () => {
    assert.strictEqual(top.length, 1);
    const box = top[0].children.filter((c) => c.name === '提出書類');
    assert.strictEqual(box.length, 1);
    assert.strictEqual(box[0].children.length, 12);
    assert.ok(box[0].editors.includes('staff@example.com'));
  });
  test('共有とURLの案内が出る', () => assert.ok(e3.alerts.pop().includes('https://drive.google.com/drive/folders/mock/塾請求システム/提出書類')));
}

// ───────── 9. 資料あつめナビ（サーバー側）─────────
console.log('\n[9] 資料あつめナビ');
{
  const e4 = createEnv(migrated, { promptText: ['さくら2026', 'boss@example.com'] });
  const g = e4.context;
  const PASS = 'さくら2026';
  const b64 = (str) => Buffer.from(str).toString('base64');
  const throws = (fn, re) => { try { fn(); } catch (e) { assert.ok(re.test(e.message), e.message); return; } assert.fail('エラーにならない'); };
  test('準備の前は「準備ができていません」', () => throws(() => g.naviLoad(PASS), /準備ができていません/));
  g.menuPrepareNavi();
  test('準備で合言葉・連絡先・フォルダ・資料あつめシートができる', () => {
    assert.strictEqual(e4.scriptProps.getProperty('NAVI_PASS'), PASS);
    assert.ok(e4.alerts.pop().includes('https://script.google.com/macros/s/mock/exec'));
    assert.strictEqual(e4.sheets['資料あつめ'].table().length, 13);
    assert.ok(e4.sheets['設定'].data.some((r) => r[0] === '資料あつめの連絡先' && r[1] === 'boss@example.com'));
  });
  test('合言葉がちがうと使えない・10回まちがえると止まる', () => {
    throws(() => g.naviLoad('ちがう'), /合言葉がちがいます/);
    for (let i = 0; i < 9; i++) { try { g.naviLoad('x'); } catch (e) { /* */ } }
    throws(() => g.naviLoad(PASS), /10分間止めています/);
    delete e4.cache.NAVI_MISS;
  });
  const res = g.naviLoad(PASS);
  test('読み込み：13の手順と状態が返る', () => {
    assert.strictEqual(res.docs.length, 13);
    assert.ok(Object.values(res.states).every((st) => st.status === '未着手'));
    assert.strictEqual(res.states['06'].folder, '06_月謝の料金表');
  });
  test('電話の答えを保存すると設定にも入る・選択肢以外は保存しない', () => {
    const st = g.naviSave(PASS, '00', { answers: { school: 'テスト塾', nssCode: '12345', api: 'ない' }, status: '電話した', worker: '山田' });
    assert.strictEqual(st.status, '電話した');
    const set = Object.fromEntries(e4.sheets['設定'].data.map((r) => [r[0], r[1]]));
    assert.strictEqual(set['NSS委託者コード'], '12345');
    assert.strictEqual(set['NSS API'], 'ない');
    throws(() => g.naviSave(PASS, '00', { answers: { api: 'たぶん' } }), /答えがちがいます/);
  });
  test('パソコンのファイルを入れると06のフォルダに入り「入れた」になる・同じ名前は(2)', () => {
    const r1 = g.naviUpload(PASS, '06', { name: '料金表.pdf', type: 'application/pdf', data: b64('%PDF-1.4 test') });
    const r2 = g.naviUpload(PASS, '06', { name: '料金表.pdf', type: 'application/pdf', data: b64('%PDF-1.4 test2') });
    assert.strictEqual(r1.name, '料金表.pdf');
    assert.strictEqual(r2.name, '料金表 (2).pdf');
    assert.strictEqual(r2.state.status, '入れた');
    assert.deepStrictEqual(Array.from(r2.state.files, (f) => f.name), ['料金表 (2).pdf', '料金表.pdf']);
    const row = e4.sheets['資料あつめ'].table().find((r) => r['No'] === '06');
    assert.strictEqual(row['状態'], '入れた');
    assert.ok(row['ファイル'].includes('料金表.pdf'));
  });
  test('入れられない種類・空のファイルは止める', () => {
    throws(() => g.naviUpload(PASS, '06', { name: 'setup.exe', data: b64('x') }), /入れられない種類/);
    throws(() => g.naviUpload(PASS, '06', { name: 'a.pdf', data: '' }), /空です/);
  });
  test('Googleドライブのリンクからコピーできる・フォルダのリンクは止める', () => {
    const src = e4.root.createFile({ name: '請求データ仕様.pdf', data: 'x' });
    const r = g.naviFromDrive(PASS, '01', 'https://drive.google.com/file/d/' + src.getId() + '/view?usp=sharing');
    assert.strictEqual(r.state.status, '入れた');
    assert.strictEqual(r.state.files[0].name, '請求データ仕様.pdf');
    throws(() => g.naviFromDrive(PASS, '01', 'https://drive.google.com/drive/folders/abcdefghijklmnopqrstuvwxyz'), /フォルダのリンク/);
    throws(() => g.naviFromDrive(PASS, '01', 'https://drive.google.com/file/d/zzzzzzzzzzzzzzzzzzzzzzzz/view'), /開けませんでした/);
    throws(() => g.naviFromDrive(PASS, '01', 'C:\\Users\\a.pdf'), /リンクではない/);
  });
  test('資料がないときは画面の表をCSV（Excelで開ける）にして07に入れる', () => {
    throws(() => g.naviSaveTable(PASS, '07', [['', '', '']]), /何も書かれていません/);
    const st = g.naviSaveTable(PASS, '07', [['兄弟割', '2人目', '5%'], ['', '', ''], ['紹介', '紹介で入塾', '入塾金半額']]);
    assert.strictEqual(st.status, '入れた');
    assert.strictEqual(st.data.table.length, 2);
    const folder = e4.root.children[0].children[0].children.find((c) => c.name === '07_割引のきまり');
    const csv = folder.files[0].blob.data;
    assert.ok(csv.startsWith('\ufeff割引の名前,'), csv);
    assert.ok(csv.includes('兄弟割,2人目,5%'));
  });
  test('わからない・ないをメモ付きで記録できる', () => {
    assert.strictEqual(g.naviSave(PASS, '02', { status: 'わからない', memo: 'NSSから届いていない' }).status, 'わからない');
    assert.strictEqual(g.naviSave(PASS, '10', { status: 'ない', memo: '紙だけで原本なし' }).status, 'ない');
    const row = e4.sheets['資料あつめ'].table().find((r) => r['No'] === '02');
    assert.ok(row['回答'].includes('NSSから届いていない'));
  });
  test('おわりにすると連絡先にメールが届く', () => {
    const r = g.naviFinish(PASS);
    assert.ok(r.sent);
    const m = e4.mails.pop();
    assert.strictEqual(m.to, 'boss@example.com');
    assert.ok(m.subject.includes('山田さん'), m.subject);
    assert.ok(m.body.includes('06 月謝の料金表：入れた（2ファイル）'), m.body);
  });
}

console.log(`\n結果: ${pass} 件成功 / ${fail} 件失敗`);
process.exit(fail ? 1 : 0);
