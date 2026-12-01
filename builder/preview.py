"""見本データを入れて、配布用カリキュラム・成績表・管理表などを PDF / PNG に書き出す（LibreOffice）。

    python3 builder/preview.py dist/合格一貫カリキュラム_マスターテンプレート.xlsm <出力フォルダ>

見本の生徒は架空（見本 太郎・東京都立大学・文系・標準パターンのチェック）。
基準日は見本用に 2027/11/20 にする（「設定」B2。テンプレートでは =TODAY()）。毎月チェック（☐）は基準日より前の期間をおおむね☑にし、一部を残して遅れを見せる。
"""
import datetime
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import fitz  # noqa: E402  (PyMuPDF)
import uno  # noqa: E402

import build as B  # noqa: E402
from lo_harness import Office, _pv  # noqa: E402

# (画像の名前, シート, 拡大率)。見本PDFはこの順（配布用→成績表→管理表→データシート→模試・自学→パターン一覧）
SHEETS = [("4_配布用カリキュラム_A3", "配布用カリキュラム", 1), ("3_成績表_A4", "成績表", 2), ("2_管理表_A3", B.PLAN, 1),
          ("1_データシート", B.INPUT, 1.5), ("6_模試・自学", "模試・自学", 1.5), ("5_パターン一覧", "パターン一覧", 1)]
SAMPLE_PDF = "合格一貫カリキュラム_見本（印刷イメージ）.pdf"
TESTS = [("英語", "文型・品詞（解釈100 1〜15）", 18, 20), ("数学", "2次関数（基礎問題精講）", 14, 20),
         ("古文", "用言の活用", 9, 10), ("英語", "関係詞（Vintage）", 34, 50), ("日本史", "原始・古代", 41, 50),
         ("数学", "三角比", 12, 20), ("現代文", "評論キーワード 1〜50", 44, 50), ("漢文", "再読文字・返読文字", 8, 10)]


def fill_sample(off, doc):
    off.set(doc, B.INPUT, "B18", "しない")
    for addr, v in (("B5", "見本 太郎"), ("B6", "見本高校"), ("B7", "高2"), ("B11", "東京都立大学"), ("B14", "文系")):
        off.set(doc, B.INPUT, addr, v)
    doc.calculateAll()
    off.run(doc, "modCurriculum.SetStandardChecks")
    doc.calculateAll()
    off.run(doc, "modCurriculum.ApplyRecommendedSilent")
    doc.calculateAll()
    plan = off.sheet(doc, B.PLAN)
    sett = off.sheet(doc, "設定")
    sett.getCellByPosition(1, 1).Value = (datetime.date(2027, 11, 20) - datetime.date(1899, 12, 30)).days   # 見本の基準日
    doc.calculateAll()
    ends = [sett.getCellByPosition(1 + i, 4).Value for i in range(B.NPER)]
    today = sett.getCellByPosition(1, 1).Value
    n = 0
    for r in range(B.FIRST, B.LAST + 1):
        for c in range(2, 2 + B.NPER):
            cell = plan.getCellByPosition(c - 1, r - 1)
            past = ends[c - 2] < today
            off_ = (r - B.FIRST) % B.BLOCK
            if past and cell.String == "☐":
                n += 1
                if n % 7:                      # 7つに1つは残して「遅れ」を見せる
                    cell.String = "☑"
            elif past and off_ == 1 and cell.String and cell.String not in ("※",) and not cell.String.startswith("☑"):
                cell.String = "☑" + cell.String
    mock = off.sheet(doc, "模試・自学")
    base = datetime.date(2026, 10, 3)
    for i, (subj, unit, sc, full) in enumerate(TESTS):
        r = 33 + i
        mock.getCellRangeByName(f"A{r}").String = unit
        mock.getCellRangeByName(f"B{r}").String = subj
        d = base + datetime.timedelta(days=7 * i)
        mock.getCellRangeByName(f"C{r}").Value = (d - datetime.date(1899, 12, 30)).days
        mock.getCellRangeByName(f"D{r}").Value = sc
        mock.getCellRangeByName(f"E{r}").Value = full
    mock.getCellRangeByName("B50").Value = 15
    mock.getCellRangeByName("B51").Value = 12
    for i in range(B.MAT_N):
        r = B.MAT_FIRST + i
        goal = mock.getCellRangeByName(f"C{r}").Value
        if mock.getCellRangeByName(f"A{r}").String and goal:
            mock.getCellRangeByName(f"D{r}").Value = max(0, round(goal * (0.75 - 0.12 * i)))
    doc.calculateAll()
    off.run(doc, "modReport.PrepareReport")
    off.run(doc, "modHandout.MakeHandout")
    doc.calculateAll()


def export_sheet(doc, sheet, path):
    ctrl = doc.getCurrentController()
    ctrl.setActiveSheet(sheet)
    areas = sheet.getPrintAreas()
    rng = sheet.getCellRangeByPosition(areas[0].StartColumn, areas[0].StartRow, areas[0].EndColumn, areas[0].EndRow) \
        if areas else sheet
    fd = uno.Any("[]com.sun.star.beans.PropertyValue", (_pv("Selection", rng),))
    doc.storeToURL(uno.systemPathToFileUrl(os.path.abspath(path)), (_pv("FilterName", "calc_pdf_Export"), _pv("FilterData", fd)))


def main(xlsm, out_dir):
    os.makedirs(out_dir, exist_ok=True)
    with Office() as off:
        doc = off.open(xlsm)
        fill_sample(off, doc)
        merged = fitz.open()
        for stem, name, zoom in SHEETS:
            pdf = os.path.join(out_dir, stem + ".pdf")
            export_sheet(doc, off.sheet(doc, name), pdf)
            with fitz.open(pdf) as d:
                d[0].get_pixmap(matrix=fitz.Matrix(zoom * 1.5, zoom * 1.5)).save(os.path.join(out_dir, stem + ".png"))
                print(stem, "pages:", len(d))
                merged.insert_pdf(d, from_page=0, to_page=0)
            os.unlink(pdf)
        merged.save(os.path.join(out_dir, SAMPLE_PDF))
        doc.close(True)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
