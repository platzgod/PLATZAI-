#!/usr/bin/env python3
"""旧Excel（2025年◯月.xlsx）→ 新システム用ブック（Googleスプレッドシートに取り込む .xlsx）へ移行する。

使い方:
    python3 -I migrate.py <旧ファイル.xlsx> <出力フォルダ> [対象請求月 例:2025-07] [--rules 個別ルール.json]

個別ルール.json（任意・氏名を含むのでリポジトリに入れない）:
    {"pauses":    [{"name": "氏名", "from": "2025-07", "to": "2025-08", "source": "旧注意点の記載"}],
     "discounts": [{"name": "氏名", "target": "講習", "method": "率(%)", "value": 5, "source": "旧注意点の記載"}],
     "notes":     [{"kind": "旧注意点", "name": "氏名", "text": "メモ", "dest": "割引"}]}

出力:
    <出力フォルダ>/塾請求システム_移行データ.xlsx … Googleドライブにアップロードしてスプレッドシートとして開く
    <出力フォルダ>/migrated.json                  … テスト（test/run_tests.js）用の同じ内容
    <出力フォルダ>/old_receipts.json              … 旧ファイルの7月入金実績（テストの照合用）

※ 出力には生徒の個人情報が入るので、リポジトリにはコミットしないこと。
"""
import datetime as dt
import json
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

# Code.gs の HEAD と同じ並び
HEAD = {
    '設定': ['項目', '値', '説明'],
    '生徒マスタ': ['生徒ID', '氏名', 'ふりがな', '支払方法', 'NSS番号', '基準年度', '基準学年NO', '現在の学年', '学年区分',
              '入塾日', '退塾日', '休塾開始月', '休塾終了月', '兄弟グループ', 'スクマネNO', '入塾きっかけ', '備考', '選択用'],
    '学年マスタ': ['学年NO', '学年', '学年区分', '翌年度の学年NO', '表示順'],
    '科目マスタ': ['明細NO', '勘定科目NO', '勘定科目', '勘定詳細', '割引区分', '備考', '選択用'],
    '料金表': ['料金コード', '名称', '科目', '金額', '備考', '選択用'],
    '契約': ['生徒', '科目', '料金コード', '金額', '数量', '開始月', '終了月', '請求する月', '内容メモ', '支払方法'],
    '割引': ['生徒', '対象', '方法', '値', '開始月', '終了月', '計上科目', '理由'],
    '臨時請求': ['請求月', '生徒', '科目', '金額', '内容', '支払方法'],
    '入金': ['入金日', '請求月', '生徒', '科目', '金額', '入金方法', '口座', '備考', '登録元', '登録日時'],
    'NSS結果貼付': [],
    '移行メモ': ['種類', '対象', '内容', '移行先（案）', '対応状況'],
}
TEXT_COLS = {'生徒ID', '請求月', '締め月', '開始月', '終了月', '請求する月', '休塾開始月', '休塾終了月', 'NSS番号', '料金コード'}

# 科目の割引区分（割引シートの「対象」で使う分類）
TAGS = {
    '授業料': [1001, 1002, 1003, 1011, 1013, 1019, 1029, 1035],
    '教材': [1004],
    '講習': [1005, 1006, 1007, 1008, 1012, 1027, 1030, 1032],
    'テスト対策': [1009, 1034],
    '模試': [1010],
    '英検': [1014, 1023],
    '施設費': [1015],
}

GRADES = [  # 学年NO, 学年, 区分, 翌年度
    (1, '小1', '小学', 2), (2, '小2', '小学', 3), (3, '小3', '小学', 4), (4, '小4', '小学', 5), (5, '小5', '小学', 6), (6, '小6', '小学', 11),
    (11, '中1', '中学', 12), (12, '中2', '中学', 13), (13, '中3', '中学', 21),
    (21, '高1', '高校', 22), (22, '高2', '高校', 23), (23, '高3', '高校', 99),
    (221, '高1H', '高校', 222), (222, '高2H', '高校', 223), (223, '高3H', '高校', 99),
    (0, '既卒・その他', '高校', 0), (99, '卒業', '卒業', 99),
]

GSC_MONTHS = '4,7,8,9,10,11,12,1'  # 旧「入力1テーブル」見出しのメモ「集金月4月分7月分…1月分」


def nk(s):
    return unicodedata.normalize('NFKC', str(s or '')).strip()


def key(name):
    """氏名の照合用（空白の有無・全角半角の違いを無視）"""
    return re.sub(r'\s+', '', nk(name))


def mk(d):
    return f'{d.year}-{d.month:02d}' if isinstance(d, (dt.date, dt.datetime)) else None


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def main(src, out_dir, target='2025-07', rules=None):
    rules = rules or {}
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.load_workbook(src, data_only=True)
    ty, tm = int(target[:4]), int(target[5:])
    fiscal = ty if tm >= 4 else ty - 1
    target_end = dt.datetime(ty + (tm == 12), tm % 12 + 1, 1) - dt.timedelta(days=1)

    memo = []  # 移行メモ

    def note(kind, who, text, dest='', status='要確認'):
        memo.append([kind, who, text, dest, status])

    # ── 科目マスタ ──
    items = []
    for r in wb['勘定明細ＮＯマスタ'].iter_rows(min_row=2, values_only=True):
        if not is_num(r[0]):
            continue
        no = int(r[0])
        tag = next((t for t, nos in TAGS.items() if no in nos), 'その他')
        items.append([no, r[1], nk(r[2]), nk(r[3]), tag, nk(r[4]) if len(r) > 4 else ''])
    item_label = {i[0]: f'{i[0]} {i[3]}' for i in items}

    # ── 生徒マスタ ──
    raw = []
    for r in wb['生徒登録マスタ'].iter_rows(min_row=4, max_row=200, values_only=True):
        if not r[0]:
            continue
        raw.append(dict(name=str(r[0]).strip(), sib=r[1], grade=r[2], div=r[3], sm=r[5], nss=r[6], nssreg=nk(r[7]),
                        enroll=r[8], leave=r[9], rest=r[10], trigger=nk(r[23]), remark=nk(r[24])))
    # 同じスクマネNOが2行（退塾→再入塾）は1行にまとめる
    by_sm = defaultdict(list)
    for s in raw:
        if is_num(s['sm']):
            by_sm[int(s['sm'])].append(s)
    students, used_ids, extra_id = [], set(), 900
    for s in raw:
        if is_num(s['sm']):
            dup = by_sm[int(s['sm'])]
            if len(dup) > 1:
                if s is not dup[-1]:
                    continue
                note('データ修正', s['name'], f'生徒登録マスタに同じ人が{len(dup)}行（退塾→再入塾）。最新の行（入塾 {mk(s["enroll"])}）にまとめました',
                     '生徒マスタ', '移行で対応済み')
            sid = f'S{int(s["sm"])}'
        else:
            extra_id += 1
            sid = f'S{extra_id}'
            note('データ修正', s['name'], f'スクマネNOが「{s["sm"] if s["sm"] else "空欄"}」で番号がないため、生徒ID {sid} を付けました', '生徒マスタ', '移行で対応済み')
        used_ids.add(sid)
        nss = s['nss']
        if nk(nss) == 'なし':
            pay = '請求なし'
        elif s['nssreg'] == '現金納入' or not is_num(nss) or nss == 0:
            pay = '現金'
        elif s['nssreg'] == '未登録':
            pay = '現金'
            note('要確認', s['name'], 'NSS「未登録」のため支払方法を「現金」にしました。NSS登録が済んだら「NSS」に変えてください', '生徒マスタ')
        else:
            pay = 'NSS'
        enroll, leave = s['enroll'], s['leave']
        if isinstance(enroll, dt.datetime) and enroll > target_end:
            note('データ修正', s['name'], f'入塾日が {enroll:%Y/%m/%d} と未来になっていたため空欄にしました（入力ミスと思われます）', '生徒マスタ', '移行で対応済み')
            enroll = None
        grade = int(s['grade']) if is_num(s['grade']) else 0
        remarks = [x for x in [s['remark'], f'旧:兄弟割{s["sib"]}' if s['sib'] else '', f'旧:NSS登録={s["nssreg"]}' if s['nssreg'] not in ('', '済み') else ''] if x]
        students.append(dict(id=sid, name=s['name'], pay=pay, nss=int(nss) if is_num(nss) and nss else '', grade=grade,
                             enroll=enroll, leave=leave, sm=s['sm'], trigger=s['trigger'], remark=' / '.join(remarks),
                             pause_from='', pause_to=''))
    name_to = {key(s['name']): s for s in students}
    nss_count = Counter(s['nss'] for s in students if s['nss'])
    for s in students:
        s['group'] = f'NSS{s["nss"]}' if s['nss'] and nss_count[s['nss']] > 1 else ''

    # 旧ファイルの入金にだけ出てくる生徒を追加
    def ensure_student(name, pay='現金'):
        k = key(name)
        if k in name_to:
            return name_to[k]
        nonlocal extra_id
        extra_id += 1
        st = dict(id=f'S{extra_id}', name=name, pay=pay, nss='', grade=0, enroll=dt.datetime(ty, tm, 1), leave=None, sm='',
                  trigger='', remark='旧ファイルの入金データにだけいた生徒', pause_from='', pause_to='', group='')
        students.append(st)
        name_to[k] = st
        note('要確認', name, f'生徒登録マスタにいない生徒が入金データにいたため {st["id"]} として追加しました。学年・入塾日・支払方法を確認してください', '生徒マスタ')
        return st

    # 注意点に書かれた休会（7/10時点のメモ）
    # 個別のルール（氏名を含むためリポジトリに入れない JSON。--rules で指定）
    for rule in rules.get('pauses', []):
        nm, f, t, src_text = rule['name'], rule['from'], rule['to'], rule.get('source', '')
        st = name_to.get(key(nm))
        if st:
            st['pause_from'], st['pause_to'] = f, t
            note('旧注意点', nm, f'「{src_text}」→ 休塾 {f}〜{t} を登録しました（違っていれば生徒マスタの休塾欄を消してください）', '生徒マスタ（休塾）', '移行で対応済み・要確認')

    def label(st):
        return f'{st["id"]} {st["name"]}'

    # ── 契約（旧「入力1テーブル」の毎月の金額）──
    contracts, extras = [], []
    contract_items = defaultdict(set)  # 生徒ID → 毎月請求している明細NO
    ws = wb['入力1テーブル ']
    for r in ws.iter_rows(min_row=10, max_row=ws.max_row, values_only=True):
        name = r[5]
        if not name:
            continue
        st = name_to.get(key(name))
        if not st:
            note('要確認', name, '入力1テーブルにいるが生徒登録マスタにいないため契約を移行できませんでした', '契約')
            continue
        H, I, J, K, L, M, N, O, P, T, U, Y = r[7], r[8], r[9], r[10], r[11], r[12], r[13], r[14], r[15], r[19], r[20], r[24]
        parts = []
        if is_num(K) and K:
            parts.append(f'レギュラー週{J or "?"}コマ {int(K):,}')
        if is_num(M) and M:
            parts.append(f'基礎特訓{L or ""} {int(M):,}')
        if is_num(O) and O:
            parts.append(f'個別/QUREO 週{N or "?"} {int(O):,}')
        g = nk(r[6])
        if is_num(I) and I > 0:
            contracts.append([label(st), item_label.get(int(H), H), '', int(I), '', '', '', '', ' / '.join(parts)])
            contract_items[st['id']].add(int(H))
        if is_num(P) and P:
            contracts.append([label(st), item_label[1015], 'P002' if P == 1375 else 'P001', '', '', '', '', '', '施設維持費'])
            contract_items[st['id']].add(1015)
        if is_num(Y) and Y:
            contracts.append([label(st), item_label[1023], '', int(Y), '', '', '', '', '英検対策（年間・毎月）'])
            contract_items[st['id']].add(1023)
        if is_num(T) and T:
            contracts.append([label(st), item_label[1010], 'P004', '', '', '', '', GSC_MONTHS, 'GSC（統一テスト）'])
            contract_items[st['id']].add(1010)
        if g:
            if '一括' in g:
                note('要確認', st['name'], f'旧メモ「{g}」：授業料一括のため毎月の授業料は0円で移行。一括分（4月請求）は来年度「臨時請求」か「契約（請求する月=4）」で登録', '契約／臨時請求')
            elif '週' in g or '月から' in g:
                note('要確認', st['name'], f'旧メモ「{g}」：変更月が来たら「契約」の今の行に終了月を入れ、新しい金額の行を追加', '契約')
        if is_num(U) and U:
            extras.append([target, label(st), item_label[1004], int(U), ('テキスト代 ' + nk(r[21])).strip(), ''])
            contract_items[st['id']].add(1004)
    # 旧データでは英検対策が振替合計に入っていなかった
    note('データ修正', '英検対策（毎月）', '旧「入力1テーブル」では英検対策の列が振替合計（X列）に含まれていませんでした（実際のNSS引落には含まれていた）。新システムでは自動で合計されます', '契約', '移行で対応済み')
    note('データ修正', 'テキスト代', f'旧「入力1テーブル」のテキスト代（単発）は {target} の「臨時請求」に移しました', '臨時請求', '移行で対応済み')
    note('要確認', 'GSC（統一テスト）', f'旧データで4,800円が入っていた中3生に、請求する月「{GSC_MONTHS}」で契約を作りました。1・2年（受ける人のみ 6・11・2月 4,000円）は「臨時請求」で登録してください', '契約')

    # ── 割引（旧「一括講習割」「注意点」からはっきり読み取れるもの）──
    discounts = []
    fy_from, fy_to = f'{fiscal}-04', f'{fiscal + 1}-03'
    lump = wb['一括講習割']
    in_lump = False
    for r in lump.iter_rows(min_row=4, values_only=True):
        nm = r[2]
        if not nm:
            continue
        if '年間英検' in nk(nm):
            in_lump = True
            continue
        st = name_to.get(key(nm))
        if not st:
            continue
        if not in_lump and nk(r[4]) == '無料':
            discounts.append([label(st), '英検', '無料', '', fy_from, fy_to, '', '一括納入特典：英検講座無料'])
    for rule in rules.get('discounts', []):
        st = name_to.get(key(rule['name']))
        if st:
            src_text = rule.get('source', '')
            discounts.append([label(st), rule.get('target', '全て'), rule.get('method', '率(%)'), rule.get('value', ''),
                              rule.get('from', fy_from), rule.get('to', fy_to), '', src_text.lstrip('※')])
            note('旧注意点', rule['name'], f'「{src_text}」→ 割引（{rule.get("target", "全て")} {rule.get("value", "")}）を登録', '割引', '移行で対応済み')
    for n in rules.get('notes', []):
        note(n.get('kind', '要確認'), n.get('name', ''), n['text'], n.get('dest', ''))
    note('要確認', '兄弟割', '旧データの兄弟割は、授業料・施設費（2人目1,375円）の金額に最初から反映済みのため、割引シートには入れていません。新しく兄弟が入るときは「割引」か料金表で設定', '割引／料金表')

    # ── 料金表（よく使う金額。契約で料金コードを選ぶと自動で入る）──
    prices = [
        ['P001', '施設維持費', item_label[1015], 2750, ''],
        ['P002', '施設維持費（兄弟2人目）', item_label[1015], 1375, ''],
        ['P003', 'QUREO', item_label[1035], 9900, ''],
        ['P004', 'GSC 中3', item_label[1010], 4800, '請求する月 4,7,8,9,10,11,12,1'],
        ['P005', 'GSC 中1・2', item_label[1010], 4000, '受ける人のみ 6・11・2月（臨時請求で）'],
        ['P006', '英検対策（年間）', item_label[1023], 9900, ''],
        ['P007', '講習テキスト 小学生', item_label[1004], 1100, ''],
        ['P008', '講習テキスト 中1・2', item_label[1004], 2200, ''],
        ['P009', 'テスト対策 1・2年', item_label[1009], 0, '金額を入れてください'],
    ]

    # ── 入金（旧ファイルの入金実績）──
    payments, old_receipts = [], []

    def parse_receipt_date(v):
        if isinstance(v, dt.datetime):
            return v, ''
        s = nk(v)
        m = re.match(r'(\d{1,2})/(\d{1,2})(.*)', s)
        if m:
            bank = re.sub(r'振込$', '', m.group(3)).strip()
            return dt.datetime(ty, int(m.group(1)), int(m.group(2))), bank
        m = re.match(r'([A-Za-z]+)(\d{1,2})/(\d{1,2})', s)
        if m:
            return dt.datetime(ty, int(m.group(2)), int(m.group(3))), m.group(1)
        return None, s

    month_hint = {}  # (生徒, 入金日) → 「◯月分」の月（同じ日の返金はまとめて同じ月）
    for sheet, hdr_row in [('振込結合シート領収入力 ', 3), ('現金シート領収入力', 2)]:
        for r in wb[sheet].iter_rows(min_row=hdr_row, values_only=True):
            m = re.search(r'(\d{1,2})月分', nk(r[10]))
            if r[7] and m:
                month_hint[(key(r[7]), str(r[1]))] = f'{ty}-{int(m.group(1)):02d}'
    for sheet, hdr_row in [('振込結合シート領収入力 ', 3), ('現金シート領収入力', 2)]:
        for r in wb[sheet].iter_rows(min_row=hdr_row, values_only=True):
            name, amount, item = r[7], r[8], r[9]
            if not name or not is_num(amount):
                continue
            d, bank = parse_receipt_date(r[1])
            method = nk(r[13]) or '現金'
            if method == 'NSS' and not bank:
                bank = '桐信'
            st = name_to.get(key(name)) or ensure_student(name, '振込' if method == '振込' else '現金')
            remark = nk(r[10])
            bill_month = month_hint.get((key(name), str(r[1])), target)
            payments.append([d, bill_month, label(st), item_label.get(int(item), item) if is_num(item) else '', amount, method, bank, remark, '移行', ''])
            old_receipts.append(dict(sid=st['id'], name=st['name'], nss=st['nss'], date=d.strftime('%Y-%m-%d') if d else None,
                                     item=int(item) if is_num(item) else None, amount=amount, method=method, sheet=sheet.strip()))

    # 現金・振込で受け取った単発の請求（GSC・英検代など）→ 臨時請求にして、請求と入金がそろうようにする
    nss_paid = {x['sid'] for x in old_receipts if x['method'] == 'NSS'}
    by_id = {s['id']: s for s in students}
    for x in old_receipts:
        if x['method'] == 'NSS' or x['amount'] <= 0 or x['item'] is None:
            continue
        st = by_id[x['sid']]
        if x['item'] not in contract_items[x['sid']]:
            extras.append([target, label(st), item_label.get(x['item'], x['item']), x['amount'], f'旧ファイルの{x["method"]}入金（{x["date"]}）から作成',
                           x['method'] if x['method'] in ('現金', '振込') else ''])
        elif st['pay'] == 'NSS' and x['sid'] not in nss_paid:
            st['pay'] = '現金'
            note('要確認', st['name'], f'NSS登録済みですが {target} は現金で支払っていたため、支払方法を「現金」にしました。NSSで引き落とす月から「NSS」に戻してください', '生徒マスタ')
    note('データ修正', '現金・振込の単発請求', f'旧ファイルで現金・振込で受け取ったGSC・英検代などは、{target} の「臨時請求」として登録しました（請求と入金をそろえるため）', '臨時請求', '移行で対応済み')

    # 旧「注意点」の全文（判断が必要なものの一覧として残す）
    for r in wb['注意点'].iter_rows(min_row=3, values_only=True):
        cells = [nk(c if not isinstance(c, dt.datetime) else c.strftime('%Y/%m/%d')) for c in r if c is not None and nk(c)]
        if not cells:
            continue
        text = ' | '.join(cells)
        if re.fullmatch(r'(ok|OK|Ok|済み)?', text):
            continue
        if re.search(r'返金|差額|相殺|追加請求|請求する|現金請求', text):
            dest = '臨時請求（返金はマイナス）'
        elif re.search(r'%|％|OFF|オフ|引き|無料|半額|割', text):
            dest = '割引'
        elif re.search(r'週\d|週[１２３]|プラン|変更', text):
            dest = '契約（終了月＋新しい行）'
        elif re.search(r'退塾|入塾|休会|休塾', text):
            dest = '生徒マスタ'
        else:
            dest = '（参考）'
        done = bool(re.match(r'^(ok|OK|Ok|済み)\b', cells[0]))
        note('旧注意点', '', text, dest, '旧ファイルで完了' if done else '確認')

    # ── 書き出し ──
    def student_row(s):
        return [s['id'], s['name'], '', s['pay'], str(s['nss']) if s['nss'] != '' else '', fiscal, s['grade'], '', '',
                s['enroll'], s['leave'], s['pause_from'], s['pause_to'], s['group'], s['sm'] if s['sm'] is not None else '', s['trigger'],
                s['remark'], label(s)]

    settings = [
        ['対象請求月', target, '今から作る請求の月（例: 2025-07）。メニュー「対象月を翌月へ進める」で更新'],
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
        ['出力フォルダID', '', 'CSVを保存するGoogleドライブのフォルダID。空欄ならマイドライブ直下'],
    ]
    order = {'データ修正': 0, '要確認': 1, '旧注意点': 2, '旧データ': 3}
    memo.sort(key=lambda m: order.get(m[0], 9))
    data = {
        'ホーム': [['このブックはGoogleスプレッドシートで使います。導入手順書に沿って Apps Script を貼り付け、メニュー「🏫 塾請求」→「初期設定」を実行してください。']],
        '設定': [HEAD['設定']] + settings,
        '生徒マスタ': [HEAD['生徒マスタ']] + [student_row(s) for s in students],
        '契約': [HEAD['契約']] + contracts,
        '割引': [HEAD['割引']] + discounts,
        '臨時請求': [HEAD['臨時請求']] + extras,
        '入金': [HEAD['入金']] + payments,
        'NSS結果貼付': [],
        '料金表': [HEAD['料金表']] + [p + [f'{p[0]} {p[1]}'] for p in prices],
        '科目マスタ': [HEAD['科目マスタ']] + [i + [item_label[i[0]]] for i in items],
        '学年マスタ': [HEAD['学年マスタ']] + [[g[0], g[1], g[2], g[3], n + 1] for n, g in enumerate(GRADES)],
        '移行メモ': [HEAD['移行メモ']] + memo,
    }
    write_xlsx(out_dir / '塾請求システム_移行データ.xlsx', data)

    def js(v):
        if isinstance(v, (dt.datetime, dt.date)):
            return {'$date': v.strftime('%Y-%m-%dT%H:%M:%S')}
        return '' if v is None else v
    (out_dir / 'migrated.json').write_text(json.dumps({k: [[js(c) for c in row] for row in v] for k, v in data.items()}, ensure_ascii=False), encoding='utf-8')
    (out_dir / 'old_receipts.json').write_text(json.dumps(old_receipts, ensure_ascii=False), encoding='utf-8')
    print(f'生徒 {len(students)}名 / 契約 {len(contracts)}行 / 臨時請求 {len(extras)}行 / 割引 {len(discounts)}行 / 入金 {len(payments)}行 / 移行メモ {len(memo)}件')
    print('出力:', out_dir / '塾請求システム_移行データ.xlsx')


def write_xlsx(path, data):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    head_fill = PatternFill('solid', fgColor='E8EEF7')
    for name, rows in data.items():
        ws = wb.create_sheet(name)
        header = rows[0] if rows else []
        for r, row in enumerate(rows, 1):
            for c, v in enumerate(row, 1):
                cell = ws.cell(r, c, v)
                h = header[c - 1] if c - 1 < len(header) and name != '設定' else None
                if r > 1 and h in TEXT_COLS:
                    cell.number_format = '@'
                    if v not in ('', None):
                        cell.value = str(v)
                elif isinstance(v, dt.datetime):
                    cell.number_format = 'yyyy/mm/dd'
                elif h in ('金額',) and isinstance(v, (int, float)):
                    cell.number_format = '#,##0'
        if name == '設定':
            for r in range(2, len(rows) + 1):
                ws.cell(r, 2).number_format = '@'
                if ws.cell(r, 2).value not in (None, ''):
                    ws.cell(r, 2).value = str(ws.cell(r, 2).value)
        if header and name != 'ホーム':
            for c in range(1, len(header) + 1):
                ws.cell(1, c).font = Font(bold=True)
                ws.cell(1, c).fill = head_fill
            ws.freeze_panes = 'A2'
            for c, h in enumerate(header, 1):
                width = max([len(str(h)) * 2 + 2] + [min(len(str(rw[c - 1])) * 1.6 + 2, 60) for rw in rows[1:] if c - 1 < len(rw) and rw[c - 1] not in (None, '')])
                ws.column_dimensions[openpyxl.utils.get_column_letter(c)].width = min(max(width, 8), 70)
        if name == '移行メモ':
            for row in ws.iter_rows(min_row=2):
                row[2].alignment = Alignment(wrap_text=True, vertical='top')
    wb.save(path)


if __name__ == '__main__':
    if len(sys.argv) < 3:
        print(__doc__)
        sys.exit(1)
    args = sys.argv[1:]
    rules = {}
    if '--rules' in args:
        i = args.index('--rules')
        rules = json.loads(Path(args[i + 1]).read_text(encoding='utf-8'))
        del args[i:i + 2]
    main(args[0], args[1], args[2] if len(args) > 2 else '2025-07', rules)
