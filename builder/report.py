"""学習達成度レポート（成績表・A4縦1枚）。

  ① 志望校までの達成度 … ドーナツ4つ（総合・テキスト・確認テスト・家庭学習時間）＋大きな％
  ② テキストの進捗     … 科目別：塾の教材・家庭学習・共通テストの毎月チェック（☑/全）・進捗率バー・予定どおり/遅れ
  ③ 確認テストの結果   … 単元別の得点率（棒・0〜100%）＋ 教科別の平均・最新・回数
  ④ 家庭学習教材の到達度 … 教材ごとの到達度（大きな横棒）・周回（現在／目標、生徒にヒアリング）

グラフ・集計の元データは印刷範囲の外（N列〜）に数式で置く。マクロなしでも更新される。
VBA の PrepareReport は ② と ④ の使っていない行を隠す（行番号は下の定数と合わせる）。
"""
from openpyxl.chart import BarChart, DoughnutChart, Reference, Series
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.chart.series import DataPoint
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import RichTextProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
from openpyxl.drawing.text import CharacterProperties, Font as DFont, Paragraph, ParagraphProperties
from openpyxl.formatting.rule import DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

import data as D

SHEET = "成績表"
FONT = "游ゴシック"
NAVY = "17358F"
SECTION = "1F4E9E"
PALE = "EEF2FB"
INK = "1D2433"
GRAY = "6B7488"
LINE = "D5DAE3"
GRID = "E3E6EC"
TRACK = "E6E9EF"
BLUE, BLUE2, ORANGE, AQUA, YELLOW = "2A78D6", "4A90DA", "EB6834", "1BAF7A", "EDA100"
PLAN = "合格一貫カリキュラム"
MOCK = "模試・自学"

# 行の配置（VBA の PrepareReport と合わせる）
SUBJ_FIRST = 22            # ② 科目の先頭行（12科目）
MAT_FIRST_ROW = 54         # ④ 教材の先頭行（10行）
MAT_N = 10
HC = 14                    # 補助データの先頭列（N）
SHOW_COL = HC + 7          # ② 科目を表示するか（U列：1/0。PrepareReport が使う）
TEST_HELP = 36             # ③ 確認テストの補助データの先頭行（N〜P列）
LASTROW = 65
# 模試・自学シートの入力欄（build.py の build_mock と合わせる）
TEST_FIRST, TEST_N = 33, 15    # 確認テスト：A=単元, B=科目, C=実施日, D=得点, E=満点, F=得点率
TIME_HEAD = TEST_FIRST + TEST_N + 1  # 49：④ 家庭学習時間の見出し
TIME_GOAL, TIME_ACT = f"B{TIME_HEAD + 1}", f"B{TIME_HEAD + 2}"   # 家庭学習時間（1週間）：目標・実績
TIME_ROW_LAST = TIME_HEAD + 2
GROUPS = ["英語", "数学", "国語", "地歴公民", "理科"]


def _font(sz, b=False, color=INK):
    return Font(name=FONT, sz=sz, b=b, color=color)


def _fill(c):
    return PatternFill("solid", fgColor=c)


def _txt(sz=800, color=GRAY, flat=False):
    cp = CharacterProperties(sz=sz, solidFill=color, latin=DFont(typeface=FONT), ea=DFont(typeface=FONT))
    body = RichTextProperties(rot=0, vert="horz") if flat else None
    return RichText(bodyPr=body, p=[Paragraph(pPr=ParagraphProperties(defRPr=cp), endParaRPr=cp)])


def _place(ws, chart, c1, r1, c2, r2):
    chart.anchor = TwoCellAnchor(_from=AnchorMarker(col=c1, row=r1), to=AnchorMarker(col=c2, row=r2))
    chart.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))
    ws.add_chart(chart)


def _merge(ws, rng, value=None, font=None, fill=None, align=None):
    ws.merge_cells(rng)
    c = ws[rng.split(":")[0]]
    if value is not None:
        c.value = value
    if font:
        c.font = font
    if fill:
        for row in ws[rng]:
            for x in row:
                x.fill = fill
    c.alignment = align or Alignment(horizontal="center", vertical="center")
    return c


def _section(ws, r, text):
    _merge(ws, f"A{r}:L{r}", text, _font(11, True, "FFFFFF"), _fill(SECTION),
           Alignment(horizontal="left", vertical="center", indent=1))
    ws.row_dimensions[r].height = 22


def _hline(ws, r, side):
    for c in range(1, 13):
        cell = ws.cell(r, c)
        cell.border = Border(left=cell.border.left, right=cell.border.right, top=cell.border.top, bottom=side)


def build(ws):
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = "2A78D6"
    for i in range(1, 13):
        ws.column_dimensions[chr(64 + i)].width = 7.8
    ws.column_dimensions["M"].width = 3
    for i in range(HC, SHOW_COL + 1):
        ws.column_dimensions[chr(64 + i)].width = 10
    thin = Side(style="thin", color=LINE)
    navy_med = Side(style="medium", color=NAVY)

    # ------------------------------------------------------------ 見出し
    _merge(ws, "A1:H1", "学習達成度レポート", _font(20, True, NAVY), align=Alignment(horizontal="left", vertical="center"))
    _merge(ws, "I1:L1", "個人指導塾 PLATZ", _font(12, True, NAVY), align=Alignment(horizontal="right", vertical="center"))
    ws.row_dimensions[1].height = 36
    _merge(ws, "I2:L2", '="作成日："&TEXT(基準日,"yyyy年m月d日")', _font(9, False, GRAY),
           align=Alignment(horizontal="right", vertical="center"))
    _hline(ws, 2, navy_med)
    ws.row_dimensions[2].height = 16
    ws.row_dimensions[3].height = 10
    info = [
        (4, [("A4:B4", "氏名"), ("C4:F4", '=IF(kName="","（未入力）",kName&"　さん")'),
             ("G4:H4", "高校・学年"), ("I4:L4", '=IF(kHighschool="","",kHighschool&"　")&kGrade')]),
        (5, [("A5:B5", "志望校"), ("C5:L5", '="第1志望　"&IF(kSchool1="","（未入力）",kSchool1)'
                                           '&IF(kSchool2="","","　／　第2志望　"&kSchool2)&IF(kSchool3="","","　／　第3志望　"&kSchool3)')]),
        (6, [("A6:B6", "コース"), ("C6:F6", '=kPatternKey'),
             ("G6:H6", "担当"), ("I6:L6", '=IF(kTantou="","",kTantou)')]),
    ]
    for r, cells in info:
        ws.row_dimensions[r].height = 22
        for i, (rng, v) in enumerate(cells):
            label = i % 2 == 0
            c = _merge(ws, rng, v, _font(9.5 if label else 11, True, NAVY if label else INK),
                       _fill(PALE) if label else None,
                       align=Alignment(horizontal="center" if label else "left", vertical="center", indent=0 if label else 1,
                                 shrink_to_fit=True))
            for row in ws[rng]:
                for x in row:
                    x.border = Border(top=thin, bottom=thin)
    ws.row_dimensions[7].height = 14

    # ------------------------------------------------------------ 補助データ（N列〜・印刷範囲外）
    ws.cell(3, HC, "集計・グラフ用（自動計算・編集不要）").font = _font(8, True, GRAY)
    # ② の科目別（N,O=塾の教材 済/全, P,Q=家庭学習 済/全, R,S=共通テスト 済/全, T=遅れ, U=表示）
    for col, t in zip(range(HC, SHOW_COL + 1), ("塾済", "塾全", "家済", "家全", "共済", "共全", "遅れ", "表示")):
        ws.cell(SUBJ_FIRST - 1, col, t).font = _font(8, True, GRAY)
    end = chr(64 + 1 + D.NPER)
    for i in range(len(D.SUBJECT_NAMES)):
        r = SUBJ_FIRST + i
        r0 = 8 + i * 6
        ko, ky = f'(設定!$B${13 + i}="○")', f'(設定!$C${13 + i}="○")'
        show = f"(({ko}+{ky})>0)"
        juku, ie = f"{PLAN}!$B${r0 + 3}:${end}${r0 + 3}", f"{PLAN}!$B${r0 + 5}:${end}${r0 + 5}"
        kyr = f"{PLAN}!$W${r0}:$Z${r0 + 5}"
        ws.cell(r, HC, f'=COUNTIF({juku},"☑")*{ko}')
        ws.cell(r, HC + 1, f'=(COUNTIF({juku},"☑")+COUNTIF({juku},"☐"))*{ko}')
        ws.cell(r, HC + 2, f'=COUNTIF({ie},"☑")*{show}')
        ws.cell(r, HC + 3, f'=(COUNTIF({ie},"☑")+COUNTIF({ie},"☐"))*{show}')
        ws.cell(r, HC + 4, f'=COUNTIF({kyr},"☑*")*{ky}')
        ws.cell(r, HC + 5, f'=COUNTIF({kyr},"?*")*{ky}')
        ky_late = "+".join(
            f'SUMPRODUCT((LEFT({PLAN}!${c}${r0}:${c}${r0 + 5},1)<>"☑")*({PLAN}!${c}${r0}:${c}${r0 + 5}<>""))'
            f'*(INDEX(期間終了日,{12 + j})<基準日)' for j, c in enumerate("WXYZ"))
        ws.cell(r, HC + 6, f'=SUMPRODUCT(({juku}="☐")*(期間終了日<基準日))*{ko}'
                           f'+SUMPRODUCT(({ie}="☐")*(期間終了日<基準日))*{show}+({ky_late})*{ky}')
        ws.cell(r, SHOW_COL, f"=IF({show},1,0)")
    s_lo, s_hi = SUBJ_FIRST, SUBJ_FIRST + len(D.SUBJECT_NAMES) - 1
    col = lambda k: chr(64 + HC + k)  # noqa: E731
    done_all = "+".join(f"SUM({col(k)}{s_lo}:{col(k)}{s_hi})" for k in (0, 2, 4))
    total_all = "+".join(f"SUM({col(k)}{s_lo}:{col(k)}{s_hi})" for k in (1, 3, 5))
    O = col(1)
    # ① 達成度：Q=元の値, O=グラフ用(0〜1), P=残り
    gauges = [
        ("総合達成度", f"=IFERROR(AVERAGE({col(3)}10:{col(3)}12),\"\")"),
        ("テキスト", f'=IF(({total_all})=0,"",({done_all})/({total_all}))'),
        ("確認テスト", f"={MOCK}!J9"),
        ("家庭学習時間", f"={MOCK}!J11"),
    ]
    Q = col(3)
    for i, (lab, f) in enumerate(gauges):
        r = 9 + i
        ws.cell(r, HC, lab)
        ws.cell(r, HC + 3, f)
        ws.cell(r, HC + 1, f"=IF(ISNUMBER({Q}{r}),MAX(0,MIN(1,{Q}{r})),0)")
        ws.cell(r, HC + 2, f"=1-{O}{r}")
    # ③ 確認テスト（N=単元のラベル, O=得点率, P=教科）
    for col_i, t in zip(range(HC, HC + 3), ("単元", "得点率", "教科")):
        ws.cell(TEST_HELP - 1, col_i, t).font = _font(8, True, GRAY)
    for i in range(TEST_N):
        r, m = TEST_HELP + i, TEST_FIRST + i
        ws.cell(r, HC, f'=IF(AND({MOCK}!A{m}="",{MOCK}!B{m}=""),"",TRIM({MOCK}!B{m}&" "&{MOCK}!A{m}))')
        ws.cell(r, HC + 1, f'=IF(ISNUMBER({MOCK}!F{m}),{MOCK}!F{m},NA())')
        expr = '""'
        for g in reversed(GROUPS):
            subs = [k for k, v in D.SUBJECT_GROUP.items() if v == g]
            cond = "OR(" + ",".join(f'{MOCK}!B{m}="{x}"' for x in subs) + ")"
            expr = f'IF({cond},"{g}",{expr})'
        ws.cell(r, HC + 2, "=" + expr)
        ws.cell(r, HC + 1).number_format = "0%"
    for r in list(range(3, s_hi + 1)) + list(range(TEST_HELP - 1, TEST_HELP + TEST_N)):
        for c in range(HC, SHOW_COL + 1):
            ws.cell(r, c).font = _font(8, False, GRAY)

    # ------------------------------------------------------------ ① 達成度
    _section(ws, 8, "① 志望校までの達成度")
    for i, (lab, _) in enumerate(gauges):
        r = 9 + i
        ch = DoughnutChart(holeSize=62)
        ch.add_data(Reference(ws, min_col=HC + 1, max_col=HC + 2, min_row=r, max_row=r), from_rows=True)
        s = ch.series[0]
        for idx, colr in ((0, BLUE if i == 0 else BLUE2), (1, TRACK)):
            pt = DataPoint(idx=idx)
            pt.graphicalProperties = GraphicalProperties(solidFill=colr, ln=LineProperties(solidFill="FFFFFF", w=19050))
            s.dPt.append(pt)
        ch.legend = None
        ch.layout = Layout(manualLayout=ManualLayout(x=0.15, y=0.06, w=0.7, h=0.9))
        _place(ws, ch, 3 * i, 8, 3 * i + 3, 15)
        c1, c3 = chr(65 + 3 * i), chr(67 + 3 * i)
        _merge(ws, f"{c1}16:{c3}16", f'=IF(ISNUMBER({Q}{r}),TEXT({Q}{r},"0%"),"—")',
               _font(20 if i == 0 else 16, True, NAVY if i == 0 else INK))
        _merge(ws, f"{c1}17:{c3}17", lab, _font(9.5, True, GRAY))
    for r in range(9, 16):
        ws.row_dimensions[r].height = 15
    ws.row_dimensions[16].height = 28
    ws.row_dimensions[17].height = 16
    _merge(ws, "A18:L18", "※ 総合達成度＝テキスト・確認テスト・家庭学習時間の平均（未入力の項目は除く）。"
                          "テキスト＝管理表の毎月チェック（☑）の割合、確認テスト＝得点率の平均、家庭学習時間＝1週間の実績÷目標。",
           _font(7.5, False, GRAY), align=Alignment(horizontal="left", vertical="center", shrink_to_fit=True))
    ws.row_dimensions[19].height = 14

    # ------------------------------------------------------------ ② テキストの進捗
    _section(ws, 20, "② テキストの進捗（塾の教材・家庭学習・共通テストの毎月チェック）")
    for rng, t in (("A21:B21", "科目"), ("C21:D21", "塾の教材"), ("E21:F21", "家庭学習"), ("G21:H21", "共通テスト"),
                   ("I21:J21", "進捗率"), ("K21:L21", "予定との比較")):
        _merge(ws, rng, t, _font(9, True, NAVY), _fill(PALE))
    ws.row_dimensions[21].height = 18
    colors = dict(D.SUBJECTS)
    for i, subj in enumerate(D.SUBJECT_NAMES):
        r = SUBJ_FIRST + i
        h = [f"{col(k)}{r}" for k in range(7)]
        done, total = f"({h[0]}+{h[2]}+{h[4]})", f"({h[1]}+{h[3]}+{h[5]})"
        _merge(ws, f"A{r}:B{r}", subj, _font(10, True, "FFFFFF"), _fill(colors[subj]))
        for rng, dn, tt in ((f"C{r}:D{r}", h[0], h[1]), (f"E{r}:F{r}", h[2], h[3]), (f"G{r}:H{r}", h[4], h[5])):
            _merge(ws, rng, f'=IF({tt}=0,"—",{dn}&" / "&{tt})', _font(10, False, INK))
        c = _merge(ws, f"I{r}:J{r}", f'=IF({total}=0,"",{done}/{total})', _font(9.5, True, INK),
                   align=Alignment(horizontal="left", vertical="center", indent=1))
        c.number_format = "0%"
        _merge(ws, f"K{r}:L{r}", f'=IF({total}=0,"",IF({h[6]}=0,"予定どおり","遅れ "&{h[6]}))', _font(10, True, INK))
        for cc in range(1, 13):
            ws.cell(r, cc).border = Border(bottom=thin)
        ws.row_dimensions[r].height = 20
    ws.conditional_formatting.add(f"I{s_lo}:I{s_hi}", DataBarRule(start_type="num", start_value=0, end_type="num",
                                                                   end_value=1, color="78A0DC"))
    ws.conditional_formatting.add(f"K{s_lo}:K{s_hi}", FormulaRule(formula=[f'LEFT($K{s_lo},2)="遅れ"'],
                                                                   font=Font(color="C81E1E", b=True), stopIfTrue=True))
    ws.conditional_formatting.add(f"K{s_lo}:K{s_hi}", FormulaRule(formula=[f'$K{s_lo}="予定どおり"'],
                                                                   font=Font(color="1E8A4A", b=True)))
    ws.row_dimensions[s_hi + 1].height = 14          # 34

    # ------------------------------------------------------------ ③ 確認テスト
    _section(ws, 35, "③ 確認テストの結果（単元別の得点率）")
    bc = BarChart()
    bc.type = "col"
    bc.gapWidth = 60
    s = Series(Reference(ws, min_col=HC + 1, min_row=TEST_HELP, max_row=TEST_HELP + TEST_N - 1), title="得点率")
    s.graphicalProperties = GraphicalProperties(solidFill=BLUE2, ln=LineProperties(noFill=True))
    bc.series.append(s)
    bc.set_categories(Reference(ws, min_col=HC, min_row=TEST_HELP, max_row=TEST_HELP + TEST_N - 1))
    bc.y_axis.scaling.min, bc.y_axis.scaling.max = 0, 1
    bc.y_axis.majorUnit = 0.2
    bc.y_axis.numFmt = "0%"
    for ax, grid in ((bc.x_axis, False), (bc.y_axis, True)):
        ax.delete = False
        ax.txPr = _txt(750, GRAY, flat=not grid)
        ax.graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill="C9CED8", w=6350))
        if grid:
            ax.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=GRID, w=6350))
        else:
            ax.majorGridlines = None
    bc.legend = None
    _place(ws, bc, 0, 35, 12, 46)
    for r in range(36, 47):
        ws.row_dimensions[r].height = 17
    # 教科別：平均・最新・回数
    heads = [("A47:C47", ""), ("D47:E47", "英語"), ("F47:G47", "数学"), ("H47:I47", "国語"), ("J47", "地歴公民"),
             ("K47", "理科"), ("L47", "全体")]
    for rng, t in heads:
        if ":" in rng:
            _merge(ws, rng, t, _font(9, True, NAVY), _fill(PALE))
        else:
            c = ws[rng]
            c.value, c.font, c.fill = t, _font(9, True, NAVY), _fill(PALE)
            c.alignment = Alignment(horizontal="center", vertical="center")
    hl, hh = TEST_HELP, TEST_HELP + TEST_N - 1
    lab_r, rate_r, grp_r = (f"${col(k)}${hl}:${col(k)}${hh}" for k in range(3))
    rows = [
        (48, "平均の得点率", lambda g: (f'=IFERROR(AVERAGEIFS({rate_r},{grp_r},"{g}"),"—")' if g
                                       else f'=IFERROR(AVERAGEIF({rate_r},">=0"),"—")'), "0%"),
        (49, "最新の得点率", lambda g: (f'=IFERROR(LOOKUP(2,1/(({grp_r}="{g}")*ISNUMBER({rate_r})),{rate_r}),"—")' if g
                                       else f'=IFERROR(LOOKUP(2,1/ISNUMBER({rate_r}),{rate_r}),"—")'), "0%"),
        (50, "実施回数", lambda g: (f'=COUNTIFS({grp_r},"{g}",{rate_r},">=0")&" 回"' if g
                                    else f'=COUNTIF({rate_r},">=0")&" 回"'), "@"),
    ]
    for r, lab, fml, fmt in rows:
        _merge(ws, f"A{r}:C{r}", lab, _font(9.5, True, NAVY))
        for (rng47, _), g in zip(heads[1:], GROUPS + [None]):
            rng = rng47.replace("47", str(r))
            if ":" in rng:
                c = _merge(ws, rng, fml(g), _font(10.5, True, INK))
            else:
                c = ws[rng]
                c.value, c.font = fml(g), _font(10.5, True, INK)
                c.alignment = Alignment(horizontal="center", vertical="center")
            if fmt != "@":
                c.number_format = fmt
        for cc in range(1, 13):
            ws.cell(r, cc).border = Border(bottom=thin)
        ws.row_dimensions[r].height = 19
    for cc in range(1, 13):
        ws.cell(47, cc).border = Border(bottom=thin)
    ws.row_dimensions[47].height = 18
    ws.row_dimensions[51].height = 14

    # ------------------------------------------------------------ ④ 家庭学習教材の到達度
    _section(ws, 52, "④ 家庭学習教材の到達度（周回は生徒にヒアリング）")
    for rng, t in (("A53:B53", "科目"), ("C53:F53", "教材名"), ("G53:J53", "到達度"), ("K53:L53", "周回（現在／目標）")):
        _merge(ws, rng, t, _font(9, True, NAVY), _fill(PALE))
    ws.row_dimensions[53].height = 18
    for i in range(MAT_N):
        r, m = MAT_FIRST_ROW + i, 20 + i
        _merge(ws, f"A{r}:B{r}", f'=IF({MOCK}!A{m}="","",{MOCK}!B{m})', _font(10, True, GRAY))
        _merge(ws, f"C{r}:F{r}", f'=IF({MOCK}!A{m}="","",{MOCK}!A{m})', _font(10, True, INK),
               align=Alignment(horizontal="left", vertical="center", indent=1, shrink_to_fit=True, wrap_text=False))
        c = _merge(ws, f"G{r}:J{r}", f"={MOCK}!E{m}", _font(12, True, INK),
                   align=Alignment(horizontal="left", vertical="center", indent=1))
        c.number_format = "0%"
        _merge(ws, f"K{r}:L{r}", f'=IF({MOCK}!A{m}="","",IF({MOCK}!D{m}="","-",{MOCK}!D{m})&" / "'
                                 f'&IF({MOCK}!C{m}="","-",{MOCK}!C{m})&" 周")', _font(10.5, False, INK))
        for cc in range(1, 13):
            ws.cell(r, cc).border = Border(bottom=thin)
        ws.row_dimensions[r].height = 27
    ws.conditional_formatting.add(f"G{MAT_FIRST_ROW}:G{MAT_FIRST_ROW + MAT_N - 1}",
                                  DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1, color="2A78D6"))
    ws.row_dimensions[64].height = 14
    _merge(ws, f"A{LASTROW}:L{LASTROW}",
           "高校・大学受験専門 個人指導塾PLATZ ／ 〒373-0817 群馬県太田市飯塚町1417-1 ／ TEL 0276-55-4230 ／ 定休日：日・水",
           _font(8, False, GRAY))
    ws.print_area = f"A1:L{LASTROW}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = 9
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 1
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.print_options.horizontalCentered = True
