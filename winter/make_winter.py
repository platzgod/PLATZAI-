"""冬期講習（復習・演習中心、指導体制1：3）の個別カリキュラム表（生徒1人1シート）を作る。

    python3 winter/make_winter.py <出力.xlsx>
"""
import sys
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

NAVY, PALE, YEL, GRAY = "1F3864", "DCE6F1", "FFF2CC", "F2F2F2"
thin = Side(style="thin", color="808080")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
F = "Meiryo UI"
N_LESSON, N_UNIT = 12, 10


def font(**k):
    return Font(name=F, **k)


def put(ws, ref, v, bold=False, size=10, fill=None, color="000000", h="left", wrap=True, box=True):
    ws[ref] = v
    c = ws[ref]
    c.font = font(bold=bold, size=size, color=color)
    c.alignment = Alignment(horizontal=h, vertical="center", wrap_text=wrap)
    if fill:
        c.fill = PatternFill("solid", fgColor=fill)
    if box:
        c.border = BOX
    return c


def area(ws, rng, fill=None):
    for row in ws[rng]:
        for c in row:
            c.border = BOX
            c.font = font(size=10)
            c.alignment = Alignment(vertical="center", wrap_text=True)
            if fill:
                c.fill = PatternFill("solid", fgColor=fill)


def merge(ws, rng, v=None, **k):
    first = rng.split(":")[0]
    area(ws, rng, k.get("fill"))
    ws.merge_cells(rng)
    if v is not None:
        put(ws, first, v, **k)


def section(ws, row, text):
    merge(ws, f"A{row}:J{row}", text, bold=True, size=11, fill=NAVY, color="FFFFFF")
    ws.row_dimensions[row].height = 20


def plan_sheet(wb):
    ws = wb.active
    ws.title = "個別カリキュラム"
    widths = dict(A=5, B=9, C=9, D=20, E=20, F=14, G=14, H=10, I=10, J=18)
    for k, v in widths.items():
        ws.column_dimensions[k].width = v

    merge(ws, "A1:J1", "冬期講習　個（子）別カリキュラム", bold=True, size=16, h="center", box=False)
    ws.row_dimensions[1].height = 30
    merge(ws, "A2:J2", "Ｃ３進学アカデミー　個（子）別指導 BRIDE　／　講習期間中の指導体制：スタッフ1名に生徒3名まで（1：3）",
          size=9, h="center", box=False)

    # 生徒情報
    section(ws, 4, "１．生徒情報")
    info = [("氏名", "学校・学年"), ("志望校・目標", "受講科目"), ("講習期間", "担当講師")]
    r = 5
    for a, b in info:
        put(ws, f"A{r}", a, bold=True, fill=PALE)
        ws.merge_cells(f"A{r}:B{r}")
        merge(ws, f"C{r}:E{r}", "", fill=YEL)
        put(ws, f"F{r}", b, bold=True, fill=PALE)
        ws.merge_cells(f"F{r}:G{r}")
        merge(ws, f"H{r}:J{r}", "", fill=YEL)
        ws.row_dimensions[r].height = 22
        r += 1

    # 講習の目標
    section(ws, 9, "２．講習の目標（「分かる」から「自分一人で解ける」へ）")
    put(ws, "A10", "科目", bold=True, fill=PALE, h="center")
    ws.merge_cells("A10:B10")
    merge(ws, "C10:J10", "講習の終わりに「一人で解ける」ようにすること（例：二次方程式の文章題を、ヒントなしで解ける）",
          bold=True, fill=PALE)
    for i in range(3):
        rr = 11 + i
        merge(ws, f"A{rr}:B{rr}", "", fill=YEL)
        merge(ws, f"C{rr}:J{rr}", "", fill=YEL)
        ws.row_dimensions[rr].height = 22

    # 復習する単元
    section(ws, 15, "３．復習する単元（講習前と講習後の理解度　◎一人で解ける　○ほぼ解ける　△説明があれば解ける　×まだ解けない）")
    heads = ["No", "科目", "", "復習する単元", "", "使う教材・範囲", "", "講習前", "講習後", "つまずきの内容（講師メモ）"]
    for j, h in enumerate(heads):
        put(ws, f"{'ABCDEFGHIJ'[j]}16", h, bold=True, fill=PALE, h="center")
    ws.merge_cells("B16:C16"); ws.merge_cells("D16:E16"); ws.merge_cells("F16:G16")
    dv = DataValidation(type="list", formula1='"◎,○,△,×"', allow_blank=True)
    ws.add_data_validation(dv)
    for i in range(N_UNIT):
        rr = 17 + i
        put(ws, f"A{rr}", i + 1, h="center")
        merge(ws, f"B{rr}:C{rr}", "", fill=YEL)
        merge(ws, f"D{rr}:E{rr}", "", fill=YEL)
        merge(ws, f"F{rr}:G{rr}", "", fill=YEL)
        for col in "HI":
            put(ws, f"{col}{rr}", "", fill=YEL, h="center")
            dv.add(f"{col}{rr}")
        put(ws, f"J{rr}", "", fill=YEL)
        ws.row_dimensions[rr].height = 20
    rs = 17 + N_UNIT
    put(ws, f"A{rs}", "", fill=GRAY)
    merge(ws, f"B{rs}:G{rs}", "「◎」になった単元の数", bold=True, fill=GRAY, h="right")
    put(ws, f"H{rs}", f'=COUNTIF(H17:H{rs-1},"◎")&"／"&COUNTA(D17:D{rs-1})', fill=GRAY, h="center")
    put(ws, f"I{rs}", f'=COUNTIF(I17:I{rs-1},"◎")&"／"&COUNTA(D17:D{rs-1})', fill=GRAY, h="center")
    put(ws, f"J{rs}", "", fill=GRAY)

    # 授業ごとの計画と記録
    p0 = rs + 2
    section(ws, p0, "４．授業ごとの計画と記録（演習 → その場で直す → 解き直し）")
    heads = ["回", "日付", "科目", "復習する単元", "演習する問題（教材・ページ）", "間違えた問題", "解き直し",
             "一人で解けた", "講師確認", "次回までの宿題"]
    for j, h in enumerate(heads):
        put(ws, f"{'ABCDEFGHIJ'[j]}{p0+1}", h, bold=True, fill=PALE, h="center")
    dvd = DataValidation(type="list", formula1='"済,途中"', allow_blank=True)
    dvy = DataValidation(type="list", formula1='"☑,－"', allow_blank=True)
    ws.add_data_validation(dvd); ws.add_data_validation(dvy)
    for i in range(N_LESSON):
        rr = p0 + 2 + i
        put(ws, f"A{rr}", i + 1, h="center")
        for col in "BCDEFGHIJ":
            put(ws, f"{col}{rr}", "", fill=YEL, h="center" if col in "BGHI" else "left")
        ws[f"B{rr}"].number_format = "m/d"
        dvd.add(f"G{rr}"); dvy.add(f"H{rr}"); dvy.add(f"I{rr}")
        ws.row_dimensions[rr].height = 24
    pe = p0 + 2 + N_LESSON
    merge(ws, f"A{pe}:F{pe}", "解き直しまで終えた回", bold=True, fill=GRAY, h="right")
    put(ws, f"G{pe}", f'=COUNTIF(G{p0+2}:G{pe-1},"済")&"回"', fill=GRAY, h="center")
    put(ws, f"H{pe}", f'=COUNTIF(H{p0+2}:H{pe-1},"☑")&"回"', fill=GRAY, h="center")
    put(ws, f"I{pe}", f'=COUNTIF(I{p0+2}:I{pe-1},"☑")&"回"', fill=GRAY, h="center")
    put(ws, f"J{pe}", "", fill=GRAY)

    # まとめ
    s0 = pe + 2
    section(ws, s0, "５．講習のまとめ（保護者様へのご報告）")
    for k, lab in enumerate(["できるようになったこと", "まだ課題が残っていること", "通常授業・家庭学習で続けること"]):
        rr = s0 + 1 + k
        merge(ws, f"A{rr}:C{rr}", lab, bold=True, fill=PALE)
        merge(ws, f"D{rr}:J{rr}", "", fill=YEL)
        ws.row_dimensions[rr].height = 36
    end = s0 + 3

    ws.print_area = f"A1:J{end}"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
    ws.print_title_rows = "1:2"
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A4"


def howto_sheet(wb):
    ws = wb.create_sheet("使い方", 0)
    ws.column_dimensions["A"].width = 100
    ws.sheet_view.showGridLines = False
    lines = [
        ("冬期講習　個（子）別カリキュラムの使い方", True),
        ("", False),
        ("■ ねらい", True),
        ("冬期講習は新しい単元ではなく「復習・定着」が中心です。生徒が自分で解き、講師はつまずいたその場で直します（指導体制1：3）。", False),
        ("この表で、生徒ごとに「どの単元を、どの問題で、一人で解けるようになったか」を計画し、記録します。", False),
        ("", False),
        ("■ 使い方（生徒1人につき1シート）", True),
        ("1. 「個別カリキュラム」シートをコピーし、シート名を生徒の名前にします（シートのタブを右クリック →「移動またはコピー」→「コピーを作成する」）。", False),
        ("2. 講習の前に、黄色のセルに書きます：１．生徒情報、２．講習の目標、３．復習する単元（講習前の理解度まで）、４．各回の予定（日付・科目・単元・演習する問題）。", False),
        ("3. 毎回の授業で、４．に「間違えた問題」を書き、解き直しが終わったら「済」、ヒントなしで解けたら「一人で解けた」に☑、講師が確かめたら「講師確認」に☑を付けます。", False),
        ("4. 講習の最後に、３．の「講習後」の理解度を付け、５．講習のまとめを書いて、保護者様へのご報告に使います。", False),
        ("", False),
        ("■ 理解度の付け方", True),
        ("◎ 一人で解ける　／　○ ほぼ解ける（小さなミスがある）　／　△ 説明があれば解ける　／　× まだ解けない", False),
        ("講習のゴールは、復習する単元を「◎」にすることです。３．の下の行に「◎」の数が自動で出ます。", False),
        ("", False),
        ("■ 印刷", True),
        ("A4縦・横幅1ページに合わせて印刷されます。", False),
    ]
    for i, (t, b) in enumerate(lines, start=1):
        c = ws.cell(i, 1, t)
        c.font = font(bold=b, size=14 if i == 1 else 10.5)
        c.alignment = Alignment(wrap_text=True, vertical="center")


def main(out):
    wb = Workbook()
    plan_sheet(wb)
    howto_sheet(wb)
    wb.active = 1
    wb.save(out)


if __name__ == "__main__":
    main(sys.argv[1])
