r"""Font size, font name, rich-text runs and merges of the template sheets, for design-doc-formatting-consistency (xlsx-formatting-scan.md).

usage: python format_extract.py <workbook.xlsx> <out.pkl>
  pickle.load -> {sheet: {"state": visible|hidden|veryHidden,
                          "cells": {(row, col): (live text, size, name, runs, shrink-to-fit, bold)},
                          "merges": [(row, col, rows, columns)]}}
  cells: the live dump's coordinates (struck and gray cells are out; a non-anchor cell of a merge never has a value).
  runs: None, or [(text, size or None, name or None, struck)] of a rich-text cell; None = the run says nothing, a bare run inherits
  the cell's font. Sheets: 表紙 機能定義書 画面設計書 ﾁｪｯｸ処理設計書 更新条件表 ﾌｧｲﾙ…仕様書 帳票設計書; the others are printed as 対象外.
"""
import os, pickle, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from live_dump import CellRichText, TextBlock, classify, fast_load

TEMPLATE = re.compile(r"表紙|機能定義書|画面設計書|ﾁｪｯｸ処理設計書|更新条件表|ﾌｧｲﾙ.*仕様書|帳票設計書")


def main():
    if len(sys.argv) != 3: sys.exit(__doc__)
    sys.stdout.reconfigure(encoding="utf-8")
    res, out = {}, []
    for ws in fast_load(sys.argv[1]).worksheets:
        if not TEMPLATE.match(ws.title): out.append(ws.title); continue
        cells = {}
        for k in sorted(k for k, x in ws._cells.items() if x.value is not None):
            c = ws._cells[k]; live = classify(c)[0]
            if live is None: continue
            runs = [(p.text, p.font.sz, p.font.rFont, bool(p.font.strike)) if isinstance(p, TextBlock) else (str(p), None, None, False)
                    for p in c.value] if isinstance(c.value, CellRichText) else None
            cells[k] = (live, c.font.sz, c.font.name, runs, bool(c.alignment.shrinkToFit), bool(c.font.b))
        res[ws.title] = {"state": ws.sheet_state, "cells": cells,
                         "merges": sorted((m.min_row, m.min_col, m.max_row - m.min_row + 1, m.max_col - m.min_col + 1) for m in ws.merged_cells.ranges)}
    with open(sys.argv[2], "wb") as f: pickle.dump(res, f)
    for t, s in res.items(): print(f"{t}\t{s['state']}\tcells={len(s['cells'])}\tmerges={len(s['merges'])}")
    print("対象外: " + (", ".join(out) or "なし"))


if __name__ == "__main__":
    main()
