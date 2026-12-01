"""元の試作ファイルの代わり（build.py の入力）を、出来上がったテンプレートから作る。

    python3 builder/make_source.py dist/合格一貫カリキュラム_マスターテンプレート.xlsm <出力.xlsx>

build.py が元の試作ファイルから使うのは、4つのシート（合格一貫カリキュラム・模試・自学・成績表・設定）の
書式（色・罫線・列幅など）だけ。管理表は元ファイルより1列多い（B列を追加している）ので、B列を除いて戻す。
"""
import sys
from copy import copy

import openpyxl
from openpyxl.utils import get_column_letter as L

KEEP = ("合格一貫カリキュラム", "模試・自学", "成績表", "設定")


def copy_ws(src, dst, cmap, style_from=None):
    style_from = style_from or {}
    for m in src.merged_cells.ranges:
        c1, c2 = cmap(m.min_col), cmap(m.max_col)
        if c1 is None or c2 is None:
            if m.min_col <= 2 <= m.max_col and m.max_col > 2:   # B列を含む結合（B〜）は C〜 として残す
                c1, c2 = 2, cmap(m.max_col)
            else:
                continue
        if (c1, m.min_row) != (c2, m.max_row):
            dst.merge_cells(start_row=m.min_row, start_column=c1, end_row=m.max_row, end_column=c2)
    for row in src.iter_rows():
        for c in row:
            nc = cmap(c.column)
            if nc is None:
                continue
            d = dst.cell(c.row, nc)
            d._style = copy(c._style)
            if not isinstance(d, openpyxl.cell.cell.MergedCell):
                d.value = c.value
    for (r, c), (sr, sc) in style_from.items():   # 書式だけ別のセルから戻す
        dst.cell(r, c)._style = copy(src.cell(sr, sc)._style)
    for r, dim in src.row_dimensions.items():
        if dim.height is not None:
            dst.row_dimensions[r].height = dim.height
    for letter, dim in src.column_dimensions.items():
        if dim.width is None:
            continue
        idx = openpyxl.utils.column_index_from_string(letter)
        for i in range(dim.min or idx, (dim.max or idx) + 1):
            nc = cmap(i)
            if nc is not None:
                dst.column_dimensions[L(nc)].width = dim.width
    dst.sheet_view.showGridLines = src.sheet_view.showGridLines
    for a in ("orientation", "paperSize", "scale", "fitToWidth", "fitToHeight"):
        setattr(dst.page_setup, a, getattr(src.page_setup, a))
    dst.page_margins = copy(src.page_margins)
    dst.print_options = copy(src.print_options)
    dst.sheet_properties.pageSetUpPr = copy(src.sheet_properties.pageSetUpPr)
    dst.sheet_properties.tabColor = copy(src.sheet_properties.tabColor)
    for cf in src.conditional_formatting:
        for rng in cf.sqref.ranges:
            c1, c2 = cmap(rng.min_col), cmap(rng.max_col)
            if c1 is None or c2 is None:
                continue
            for rule in cf.rules:
                dst.conditional_formatting.add(f"{L(c1)}{rng.min_row}:{L(c2)}{rng.max_row}", copy(rule))


def main(src_path, out_path):
    wb = openpyxl.load_workbook(src_path)      # 書式（スタイル番号）を共有するため、同じブックの中で作り直す
    for name in KEEP:
        old = wb[name]
        old.title = "_" + name
        ws = wb.create_sheet(name)
        style_from = {}
        if name == "合格一貫カリキュラム":
            cmap = lambda c: c if c == 1 else (None if c == 2 else c - 1)  # noqa: E731
            # 元のB列は新しいB列とC列の両方に写っている。帯の結合の左上（B列）の書式を戻す
            style_from = {(r, 2): (r, 2) for r in range(1, old.max_row + 1)}
            style_from[(1, 21)] = (2, 22)      # 氏名欄（V1 は後で文字を大きくしているので V2 から）
        elif name == "模試・自学":
            cmap = lambda c: c  # noqa: E731
            style_from = {(27, c): (29, c) for c in range(1, 11)}   # 教材の最後の行（29行目＝元の27行目）
        else:
            cmap = lambda c: c  # noqa: E731
        copy_ws(old, ws, cmap, style_from)
        if name == "模試・自学":
            ws.row_dimensions[27].height = old.row_dimensions[29].height
    for ws in list(wb.worksheets):
        if ws.title not in KEEP:
            wb.remove(ws)
    for n in list(wb.defined_names):
        del wb.defined_names[n]
    wb.save(out_path)


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
