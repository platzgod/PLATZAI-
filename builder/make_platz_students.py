"""生徒ごとの「個（子）別カリキュラム」を作る（PLATZ のロードマップ版）。

    python3 builder/make_platz_students.py <生徒.json> <参考書ルート.json> <出力フォルダ> [--no-excel]

出力（生徒ごとのフォルダ）：
    プロフィール.md / カリキュラム.md / 進捗記録.md   … OneDrive「高校生カリキュラム（コー）」のひな形の形
    合格一貫カリキュラム_<氏名>.xlsm               … 完成版テンプレートに生徒の情報を入れたもの
                                                   （講座はウイングネットのパターン、【塾】【家】は PLATZ の教材）
生徒.json・参考書ルート.json と出力は個人情報なので、リポジトリに入れないこと。
"""
import copy
import datetime
import json
import os
import re
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import openpyxl  # noqa: E402
from openpyxl.styles import Alignment, Font  # noqa: E402

import build as B  # noqa: E402
import data as D  # noqa: E402
import handout as H  # noqa: E402
import platz_route as P  # noqa: E402
import report as RP  # noqa: E402

TEMPLATE = os.path.join(HERE, "..", "dist", "合格一貫カリキュラム_マスターテンプレート.xlsm")
TODAY = datetime.date.today().isoformat()
KYOTE_LINE = {"国立文系": ["理科基礎（2科目・科目は要確認）", "情報Ⅰ"], "国立理系": ["地歴公民（1科目・科目は要確認）", "情報Ⅰ"]}


# ------------------------------------------------------------------ 生徒ごとの設定
def setup(st, univ):
    """判定（パターン・系統）と、どの科目を計画に入れるかを決める"""
    inp = dict(school1=st.get("school1") or "", bunri=st.get("bunri") or "文系",
               pattern_manual=st.get("pattern_manual"), tier=None)
    j = B.judge(inp, univ)
    system = j["system"]
    s = dict(st)
    s["kokuritsu"] = system.startswith("国立")
    s["hoshu"] = "補講" in (st.get("note") or "")
    juko = st.get("juko") or ""
    s.setdefault("history", [])
    s.setdefault("science", [])
    if s["hoshu"]:
        s.update(kokugo=False, history=[], science=[], kyote_only=[])
    else:
        s["no_math"] = system == "私大文系" and "数学" not in juko and "取り放題" not in juko and "通い放題" not in juko
        s["kokugo"] = system != "私大理系"
        if system.endswith("文系") and not s["history"]:
            s["history"] = ["地歴（未定）"]
        if system == "国立理系" and not s["science"]:
            s["science"] = ["化学", "物理（または生物）"]
        if system == "私大理系" and not s["science"]:
            s["science"] = ["物理（または化学）"]
        s["kyote_only"] = KYOTE_LINE.get(system, [])
    a = []
    if st.get("route"):
        a.append("教材は「参考書ルート一覧」のこの生徒の行のとおり。英語長文は（一覧では別紙のため）PLATZの英語長文ロードマップから志望校のレベルで選んだ")
    else:
        a.append("「参考書ルート一覧」にこの生徒の行がないため、教材はPLATZのロードマップから志望校のレベル"
                 f"（{P.level_of(j['pattern']) if not s['hoshu'] else 'C'}：S＝東大／A＝難関／B＝標準／C＝基礎）で選んだ")
    if not st.get("school1"):
        a.append(f"志望校が「{st.get('target_label') or '未定'}」のため、{j['pattern']}の形で作った。志望校が決まったら作り直す")
    if "地歴（未定）" in s["history"]:
        a.append("地歴の科目（日本史／世界史）が未記入のため、両方に使える書き方にした（Excel は日本史の欄に仮に入れた）")
    if any("または" in x for x in s["science"]):
        a.append("理科の科目が未記入のため、" + "・".join(s["science"]) + " で仮に組んだ")
    if s.get("kyote_only"):
        a.append("共通テストだけで使う科目（" + "・".join(s["kyote_only"]) + "）は、PLATZのロードマップに教材がないため、教材名は仮")
    a.append("月への割り振りは、教材の冊数で期間を等分した目安。初回面談で今の進み具合を確認して直す")
    s["assumptions"] = a
    return j, s


def checks_for(j, s):
    c = {k: list(v) for k, v in B.standard_checks(j["system"]).items()}
    hist = [h for h in s["history"] if h in ("日本史", "世界史")]
    if hist:
        for h in ("日本史", "世界史", "地理"):
            c[h] = [h in hist, h in hist and s["kokuritsu"]]
    sci = [x.split("（")[0] for x in s["science"]]
    if sci and j["system"].endswith("理系"):
        for x in ("物理", "化学", "生物"):
            c[x] = [x in sci, x in sci and s["kokuritsu"]]
    if s.get("no_math"):
        c["数学"] = [False, c["数学"][1]]
    if s["hoshu"]:
        c = {k: [k in ("英語", "数学"), False] for k in c}
    return {k: tuple(v) for k, v in c.items()}


# ------------------------------------------------------------------ Markdown
def md_profile(st, j, s, plan):
    target = st.get("school1") or st.get("target_label") or "（未記入）"
    if st.get("school1") and st.get("faculty"):
        target += "　" + st["faculty"]
    heigan = "・".join(x for x in (st.get("school2"), st.get("school3")) if x) or "（未記入）"
    dev = lambda k: f"偏差値 {st[k]}" if st.get(k) else "（未記入）"  # noqa: E731
    lines = [
        f"# {st['name']}のプロフィール", "", f"- 最終更新日: {TODAY}", "",
        "## 基本情報", "", "| 項目 | 内容 |", "|---|---|",
        f"| 氏名 | {st['name']} |", "| 読み(ふりがな) | （未記入） |", "| 呼び名・別名 | （未記入） |",
        f"| 学年 | {st['grade']} |", f"| 学校名 | {st.get('highschool') or '（未記入）'} |", "| 入塾日 | （未記入） |",
        "| 指導形式 | （未記入） |", "| 担当 | （未記入） |",
        f"| 受講科目 | {st.get('juko') or '（未記入）'} |",
        f"| 受講日 | {st.get('days') or '（未記入）'} |", "",
        "## 志望・目標", "", "| 項目 | 内容 |", "|---|---|",
        "| 進路の方向性 | 大学進学 |" if not s["hoshu"] else "| 進路の方向性 | （未記入） |",
        "| 受験方式 | （未記入） |",
        f"| 第一志望 | {target} |", f"| 併願候補 | {heigan} |",
        f"| 文理 | {st.get('bunri') or '（未記入）'} |",
        f"| ウイングネットのパターン | {j['pattern'] if st.get('wn', True) else '（ウイングネットなし）'} |",
        f"| 英検 | {st.get('eiken') or '（未記入）'} |", "",
        "## 現状", "", "| 科目 | 現在の学力・成績 | 得意・苦手 |", "|---|---|---|",
        f"| 総合 | {dev('dev')} | （未記入） |", f"| 英語 | {dev('dev_e')} | （未記入） |",
        f"| 数学 | {dev('dev_m')} | （未記入） |", f"| 国語 | {dev('dev_j')} | （未記入） |",
        "| その他 | （未記入） | （未記入） |", "",
        "## 面談メモ・特記事項", "",
    ]
    if st.get("note"):
        lines.append(f"- 一覧表の備考：{st['note']}")
    if st.get("dev"):
        lines.append("- 偏差値は「参考書ルート一覧」の記載（模試名・時期は未記入）")
    lines.append("- 出典：00AIGod の「高校生一覧_高1高2」「★高校生一覧表」「参考書ルート一覧」（2026-12-21 に読み込み）")
    return "\n".join(lines) + "\n"


def md_curriculum(st, j, s, plan):
    y3 = plan["y3"]
    cols = P.periods(st["grade"], y3)
    target = st.get("school1") or st.get("target_label") or "（未記入）"
    if st.get("school1") and st.get("faculty"):
        target += "　" + st["faculty"]
    juko = st.get("juko") or ""
    L = [f"# {st['name']}の合格ロードマップ", "",
         f"- 最終更新日: {TODAY}",
         f"- 対象期間: 2027年1月 〜 {y3 + 1}年2月（{y3 + 1}年2月の入試まで）",
         f"- ゴール: {target}",
         "- 教材の出典: PLATZのロードマップ（00AIGod/ロードマップ2027）" + ("と、参考書ルート一覧のこの生徒の行" if st.get("route") else ""),
         f"- ウイングネットの講座: {'Excel「合格一貫カリキュラム_' + st['name'] + '.xlsm」（パターン：' + j['pattern'] + '）' if st.get('wn', True) else 'なし（一覧表でウイングネット×）'}",
         "- 見本: [../_サンプル/立教大学_環境学部_合格ロードマップ.md](../_サンプル/立教大学_環境学部_合格ロードマップ.md)", ""]
    if s["hoshu"]:
        L += ["> **授業補講の生徒です。** 学校の授業の補講（英語・数学）を中心にし、下の教材は基礎を固めるための目安です。"
              "志望校と文理が決まったら、計画を作り直します。", ""]
    L += ["## 受験方式のポイント", "", "- （未記入。志望学部と受験方式が決まり次第、出典を添えて記入）", "",
          "## 志望学部・学科について", "", "- （未記入）", "",
          "## 学習の進め方", "", "1. 教材ごとに目標を設定", "2. 月ごとに進捗をチェック",
          "3. 進捗状況を反映して、合格までの残りの距離を確認", "4. 計画通りに進めて合格へ", "",
          "## 期の区分", "", "| 期間 | 区分 |", "|---|---|"]
    ki = (P.KI_KOU1 if st["grade"] == "高1" else []) + P.KI
    for (name, ms), (_, label) in zip(cols, ki):
        L.append(f"| {name}（{P.ym(ms[0])}〜{P.ym(ms[-1])}） | {label} |" if len(ms) > 1 else f"| {name}（{P.ym(ms[0])}） | {label} |")
    L += ["", "## 教材別の計画", "",
          "表の見方：**開始**＝その期に始める／**継続**＝続ける／**完成**＝その期に終える／**復習**＝終えた後も毎週の復習を続ける。"
          "【塾】は塾の授業で使う教材、【家】は家庭学習の教材。進捗率は未記録（—）。", ""]
    head = "| 教材 | 目標 | " + " | ".join(c[0] for c in cols) + " | 進捗率 |"
    sep = "|---|---|" + "---|" * len(cols) + "---|"
    for title, books in plan["sections"]:
        if not books:
            continue
        subj_base = title.split("（")[0]
        mark = ""
        if title not in ("過去問", "共通テストだけで使う科目"):
            taught = subj_base in juko or "放題" in juko or (subj_base == "国語" and "国語" in juko)
            mark = "（塾で受講）" if taught else "（自学）"
        L += [f"### {title}{mark}", "", head, sep]
        for b in books:
            cells = [P.cell_text(b, ms) for _, ms in cols]
            L.append(f"| 【{b.role}】{b.name} | {P.GOAL.get(b.cat, '')} | " + " | ".join(cells) + " | — |")
        L.append("")
    L += ["## 合格までの残りの距離", "", "| 科目 | 残りの距離 | ひとこと |", "|---|---|---|"]
    for title, books in plan["sections"]:
        if title in ("過去問",):
            continue
        L.append(f"| {title} | 未評価 | 初回の面談・模試の後に入力 |")
    L += ["| **総合** | 未評価 | 初回の面談・模試の後に入力 |", "",
          "## 見直しのタイミング", "",
          "- 定期テストの後・模試の後・毎月末に、進捗率と「残りの距離」を見直す",
          "- 冬期講習（復習・演習中心、指導体制1：3）は、この計画の「開始」「継続」の教材の復習に使う", "",
          "## 作成時の前提（要確認）", ""]
    for n in s.get("assumptions", []):
        L.append(f"- {n}")
    return "\n".join(L) + "\n"


def md_progress(st):
    return (f"# {st['name']}の進捗記録\n\n新しい記録を上に追記していく。\n\n## {TODAY}\n\n"
            "- 実施内容: 個（子）別カリキュラム（合格ロードマップ）を作成\n- 出来たこと・課題: （未記入）\n"
            "- テスト・模試の結果: （未記入）\n- 次回までの宿題・次回の予定: 初回面談で教材の進み具合と現状の学力を確認する\n"
            "- カリキュラムの変更点(あれば): なし（初版）\n")


# ------------------------------------------------------------------ Excel
def excel_months(y3):
    return ([(y3, 1), (y3, 2), (y3, 3), (y3, 4)] + [(y3, m) for m in range(4, 9)] + [(y3, 8), (y3, 8)]
            + [(y3, m) for m in range(9, 13)] + [(y3 + 1, 1), (y3 + 1, 2)])


SEGMENTS = [(0, 3), (4, 10), (11, 14), (15, 16)]   # 冬期〜春期／4月〜夏期／9〜12月／直前期


def excel_block_of(section_title, checks):
    t = section_title.split("（")[0]
    if section_title == "地歴（未定）":
        return "世界史" if checks["世界史"][0] and not checks["日本史"][0] else "日本史"
    return t if t in D.SUBJECT_NAMES else None


BAND_PT = 7.5
COL_CHARS = 5.0          # 管理表の1列（幅6.6・7.5pt）に入る全角文字数の目安


def text_width(t):
    """全角=1、半角=0.55 として文字幅を見積もる"""
    return sum(0.55 if ord(ch) < 0x2E80 else 1.0 for ch in t)


def short_name(n):
    """帯に書くための短い書名。（学校配布の文法書）などの補足は外す（（復習）は残す）"""
    return re.sub(r"（(?!復習）)[^）]*）", "", n).strip() or n


def fit_label(role, names, ncols):
    """帯の幅に収まるように教材名を並べる。入りきらない分は「ほかN冊」にまとめる"""
    cap = ncols * COL_CHARS
    names = list(dict.fromkeys(short_name(n) for n in names))
    for prefix in (f"【{role}】", ""):
        for more in (" ほか{}冊", " など"):
            for k in range(len(names), 0, -1):
                rest = len(names) - k
                t = prefix + "・".join(names[:k]) + (more.format(rest) if rest else "")
                if text_width(t) <= cap:
                    return t
    t, first = "", names[0]            # 1冊目だけでも入らないときは途中で切る
    for ch in first:
        if text_width(t + ch + "…") > cap:
            break
        t += ch
    return t + "…"


def band_values(vals, role):
    """月ごとの教材名リスト → 列ごとの帯の文言。期（SEGMENTS）ごとに切れ目のない1本の帯にする"""
    spans = []
    for a_, b_ in SEGMENTS:
        act = [c for c in range(a_, b_ + 1) if vals[c]]
        if act:
            spans.append([act[0], act[-1]])
    merged = []                        # 短い帯（2列以下）は隣とつながっていればまとめる（直前期は別のまま）
    for sp in spans:
        if (merged and merged[-1][1] + 1 == sp[0] and sp[0] < SEGMENTS[-1][0]
                and (sp[1] - sp[0] < 2 or merged[-1][1] - merged[-1][0] < 2)):
            merged[-1][1] = sp[1]
        else:
            merged.append(sp)
    out = [""] * B.NPER
    for a_, b_ in merged:
        names = list(dict.fromkeys(n for c in range(a_, b_ + 1) for n in vals[c]))
        txt = fit_label(role, names, b_ - a_ + 1)
        for c in range(a_, b_ + 1):
            out[c] = txt
    return out


def override_materials(ws, plan, checks, subjects, school):
    """管理表の【塾】【家】の帯を PLATZ の教材に差し替える"""
    em = excel_months(plan["y3"])
    by_block = {}
    for title, books in plan["sections"]:
        for b in books:
            blk = excel_block_of(b.subject, checks)
            if blk:
                by_block.setdefault(blk, []).append(b)
    kako = [b for t, bs in plan["sections"] if t == "過去問" for b in bs if b.cat == "過去問"]
    for s_i, subj in enumerate(D.SUBJECT_NAMES):
        if subjects[subj][0] != "○":
            continue
        r0 = B.FIRST + s_i * B.BLOCK
        books = by_block.get(subj, []) + [P.Book(subj, "過去問", "志望校の過去問", "塾", kako[0].months)] if kako else by_block.get(subj, [])
        for off, role in ((2, "塾"), (4, "家")):
            for m in list(ws.merged_cells.ranges):
                if m.min_row in (r0 + off, r0 + off + 1) and m.min_col >= 2 and m.max_col <= 1 + B.NPER:
                    ws.unmerge_cells(str(m))
            vals = []
            for c, mon in enumerate(em):
                act = [b.name for b in books if b.role == role and mon in b.months]
                if not act and role == "家":
                    act = [b.name + "（復習）" for b in books if b.role == "家" and b.memory and b.months
                           and b.months[-1] < mon <= (b.keep_to or b.months[-1])][:1]
                vals.append(act)
            vals = band_values(vals, role)
            band_font = copy.copy(ws.cell(r0 + off, 2).font)
            band_font = Font(name=band_font.name, sz=BAND_PT, b=band_font.b, color=band_font.color)
            for c in range(B.NPER):
                ws.cell(r0 + off, 2 + c).value = None
                ws.cell(r0 + off + 1, 2 + c).value = None
            c = 0
            while c < B.NPER:
                if not vals[c]:
                    c += 1
                    continue
                e = c
                while e + 1 < B.NPER and vals[e + 1] == vals[c]:
                    e += 1
                cell = ws.cell(r0 + off, 2 + c)
                cell.value = vals[c]
                cell.font = copy.copy(band_font)          # 帯の書き始めの列によらず同じ文字サイズにする
                cell.alignment = Alignment(horizontal="center", vertical="center", shrink_to_fit=True)
                if e > c:
                    ws.merge_cells(start_row=r0 + off, start_column=2 + c, end_row=r0 + off, end_column=2 + e)
                for k in range(c, e + 1):
                    ws.cell(r0 + off + 1, 2 + k).value = "☐"
                c = e + 1


def mock_materials(plan, s):
    per = []
    for title, books in plan["sections"]:
        if title in ("過去問",):
            continue
        per.append([b for b in books if b.role == "家" and b.cat not in ("数学復習", "図説", "共テ")])
    chosen, rnd = [], 0
    while len(chosen) < B.MAT_N - 2 and any(rnd < len(f) for f in per):
        for f in per:
            if rnd < len(f) and len(chosen) < B.MAT_N - 2:
                chosen.append(f[rnd])
        rnd += 1
    rows = [(b.name, b.subject.split("（")[0], 10 if b.memory else 3, f"{P.ym(b.months[0])}〜{P.ym(b.months[-1])}")
            for b in chosen]
    if s["kokuritsu"]:
        rows.append(("共通テスト過去問", "全科目", 3, f"{P.ym((plan['y3'], 9))}〜{P.ym((plan['y3'] + 1, 1))}"))
    rows.append(((s.get("school1") or "志望校") + "の過去問", "全科目", 3, f"{P.ym((plan['y3'], 10))}〜{P.ym((plan['y3'] + 1, 2))}"))
    return rows


def make_excel(st, j, s, plan, checks, out_path):
    wb = openpyxl.load_workbook(TEMPLATE)
    ws_in, ws_plan, ws_ho, ws_mock, ws_set = wb[B.INPUT], wb[B.PLAN], wb[H.SHEET], wb["模試・自学"], wb["設定"]
    # データシート
    vals = {5: st["name"], 6: st.get("highschool") or None, 7: st["grade"], 8: None,
            11: st.get("school1") or None, 12: st.get("school2") or None, 13: st.get("school3") or None,
            14: st.get("bunri") or "文系", 15: st.get("dev"), 16: st.get("pattern_manual"), 17: "上段", 18: "しない"}
    for r, v in vals.items():
        ws_in.cell(r, 2).value = v
    for i, it in enumerate(D.ITEM_NAMES):
        ws_in.cell(B.CHK_FIRST + i, 2).value = "✓" if checks[it][0] else None
        ws_in.cell(B.CHK_FIRST + i, 3).value = "✓" if checks[it][1] else None
    ws_set["B1"] = plan["y3"]
    # 管理表
    subjects = B.subjects_from_checks(checks)
    db_index = {(r[0], r[1], r[2], r[3]): r[4] for r in D.build_db()}
    B.reflect(ws_plan, j, checks, subjects, db_index, st.get("school1") or "志望校")
    override_materials(ws_plan, plan, checks, subjects, st.get("school1") or "志望校")
    for i, subj in enumerate(D.SUBJECT_NAMES):
        r = B.FIRST + i * B.BLOCK
        ko, ky = subjects[subj]
        show = bool(ko or ky)
        for k in range(B.BLOCK):
            ws_plan.row_dimensions[r + k].hidden = not show or (show and not ko and k >= 2 and not ws_plan.cell(r + k, B.COL_KY).value)
    # 配布用
    H.write_rows(ws_ho, H.handout_rows(ws_plan, subjects, B.FIRST, B.BLOCK, B.COL_KY), H.summary_text(j, checks),
                 dict(D.SUBJECTS))
    # 模試・自学 ② 家庭学習推奨教材
    for r in range(B.MAT_FIRST, B.MAT_FIRST + B.MAT_N):
        for c in (1, 2, 3, 4, 6):
            ws_mock.cell(r, c).value = None
    for i, (name, subj, goal, span) in enumerate(mock_materials(plan, s)[:B.MAT_N]):
        r = B.MAT_FIRST + i
        ws_mock.cell(r, 1).value, ws_mock.cell(r, 2).value, ws_mock.cell(r, 3).value = name, subj, goal
        ws_mock.cell(r, 6).value = span
    # 成績表はグラフごと作り直す（openpyxl はグラフを読み込めないため）
    idx = wb.sheetnames.index("成績表")
    cn = wb["成績表"].sheet_properties.codeName
    wb.remove(wb["成績表"])
    ws_rep = wb.create_sheet("成績表", idx)
    ws_rep.sheet_properties.codeName = cn
    RP.build(ws_rep)
    wb.active = wb.sheetnames.index(B.INPUT)
    for ws in wb.worksheets:
        ws.sheet_view.tabSelected = ws.title == B.INPUT
    tmp = tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False).name
    wb.save(tmp)
    B.package_xlsm(tmp, out_path, [ws.sheet_properties.codeName for ws in wb.worksheets])
    os.unlink(tmp)


# ------------------------------------------------------------------ 全体
def main(students_path, routes_path, out_dir, excel=True):
    students = json.load(open(students_path, encoding="utf-8"))
    routes = json.load(open(routes_path, encoding="utf-8"))
    univ = B.univ_table()
    summary = []
    for st in students:
        j, s = setup(st, univ)
        s.setdefault("assumptions", [])
        s["assumptions"] += st.get("assumptions", [])
        if st.get("route") and st["route"] not in routes:
            raise SystemExit(f"参考書ルートがない：{st['route']}")
        plan = P.plan_student(s, j["pattern"], routes.get(st.get("route")))
        checks = checks_for(j, s)
        d = os.path.join(out_dir, st["name"])
        os.makedirs(d, exist_ok=True)
        open(os.path.join(d, "プロフィール.md"), "w", encoding="utf-8").write(md_profile(st, j, s, plan))
        open(os.path.join(d, "カリキュラム.md"), "w", encoding="utf-8").write(md_curriculum(st, j, s, plan))
        open(os.path.join(d, "進捗記録.md"), "w", encoding="utf-8").write(md_progress(st))
        xl = None
        if excel and st.get("wn", True):
            xl = os.path.join(d, f"合格一貫カリキュラム_{st['name']}.xlsm")
            make_excel(st, j, s, plan, checks, xl)
        nbooks = sum(len(b) for _, b in plan["sections"])
        summary.append(dict(name=st["name"], grade=st["grade"], pattern=j["pattern"], level=plan["level"], books=nbooks,
                            excel=bool(xl)))
        print(f"{st['grade']} {st['name']}: {j['pattern']} / レベル{plan['level']} / 教材{nbooks} / Excel {'あり' if xl else 'なし'}")
    json.dump(summary, open(os.path.join(out_dir, "_一覧.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2], sys.argv[3], excel="--no-excel" not in sys.argv)
