"""Change-marking and layout hygiene scan of ONE design-doc workbook (design-doc-writing-rules W12-W14).

usage: python marking_scan.py <workbook.xlsx> <out.txt> [--hidden] [--tsv]

Reads the workbook straight from the zip (no openpyxl load, no Excel, never writes the workbook) and prints
candidates — not findings — for three rules. Read each one in the workbook or the dump before reporting it.

  W12  blank rows before a major heading (col B 「Ⅰ．」「Ⅱ．」… ; the first heading of a sheet is skipped).
       Two blank rows are the rule; one is fine right under a shape/picture (I/O関連図, 画面ﾚｲｱｳﾄ); three or more
       is NG. A row is NOT blank when it has a value in cols A-CZ (struck text counts: the row is still there),
       is covered by a shape/picture, by a merged cell whose anchor holds text, or is a table row (>= 10 cells with a
       left/right/bottom border; a row with only top borders - the line under a table - is blank). Hidden rows are
       neither counted nor treated as content, even with text in them. Revision-margin cells (col >= DA) are ignored.
  W13  struck rows with no change memo at all: a block of consecutive rows holding struck text in cols A-CZ (a
       struck merged cell spans all its rows; rows with nothing in A-CZ do not break a block) where no row of the
       block carries a memo — any text at col >= DA, or a 「yyyy/m/d … 追加|削除|変更|修正」 cell anywhere on the
       row (some sheets keep memos in their own column). A memo on the row directly above/below is shown as
       context ("隣接行に履歴") — in 更新条件表 the 取得条件 panel and the update table share rows, so it is
       usually another change's memo.
  W14  changed text not coloured. Every memo row (memo date + the row's cells, including a merged cell that
       spans the row) is classified: coloured (live text in a non-black, non-gray colour), replace-black (struck
       text directly followed by black live text of the same shape: `[-D-]C`, `[-②-]①`, `[-LEFT-]INNER`),
       row-black (a 変更/追加/修正 memo, no colour and no struck text on the row), or neutral (struck only = a
       deletion). Per memo date over the workbook, coloured / (coloured + replace-black + row-black) is the
       author's convention; when it is >= 0.6 with >= 2 coloured rows, the date's replace-black and row-black
       rows are candidates (a sheet whose own rows of that date are mostly black is skipped). A row-black row
       next to (±2 rows) a change that has no memo is left out: the memo is probably that change's, misplaced.

Sheets skipped: 詳細設計*, *画面ｲﾒｰｼﾞ*, names containing 参考, 更新条件表記載例; W13/W14 also skip 表紙* and
改訂履歴* (the cover's 改訂履歴 is not reviewed). Hidden sheets only with --hidden (findings there: 【非表示】).
--tsv writes one tab-separated line per candidate instead of the readable report (for corpus counts).
"""
import argparse, html, posixpath, re, sys, zipfile
from collections import defaultdict

LAST_COL = 104  # CZ; DA (105) onwards is the revision margin
T = re.compile(r"<t[^>]*>(.*?)</t>", re.S)
STRIKE = re.compile(r'<strike(?! val="(?:0|false)")')
HEADING = re.compile(r"^\s*[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ]\s*[．.]")
DATE = r"((?:19|20)\d{2})\s*[/.年]\s*(\d{1,2})\s*[/.月]\s*(\d{1,2})"
MEMO_BODY = re.compile(r"^\s*" + DATE + r"\s*\S{2}", re.S)  # 「2026/10/26 林田 NCRN-9784 …」 in col 59 too
ROMAN = "ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩⅪⅫ"
MEMO_DATE = re.compile(DATE)
ACTION = re.compile(r"(追加|削除|変更|修正|訂正|移動|記載)")
REVERT = re.compile(r"取消|取り消|戻し|元に戻")
SKIP_ALL = re.compile(r"^詳細設計|画面ｲﾒｰｼﾞ|参考|^更新条件表記載例")
# W13/W14: the cover/revision history is not reviewed; memo/補足/QA/comparison sheets are not design content
SKIP_MARK = re.compile(r"^表紙|改訂履歴|補足|^QA|比較|^step|ﾒﾓ|メモ|検討|帳票ｲﾒｰｼﾞ")
# a hidden leftover/withdrawn sheet gets one line from design-doc-internal-consistency, no content review
LEFTOVER = re.compile(r"^bk_|_bk$|_BK$|^削除\)|_削除$|\(削除\)$|^×|^不要|不要$|^old_|_old$|^JAGUR_")
TABLE_BORDER_CELLS = 10
PALETTE = ("000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF 00FFFF 000000 FFFFFF FF0000 00FF00 0000FF FFFF00 FF00FF "
           "00FFFF 800000 008000 000080 808000 800080 008080 C0C0C0 808080 9999FF 993366 FFFFCC CCFFFF 660066 FF8080 "
           "0066CC CCCCFF 000080 FF00FF FFFF00 00FFFF 800080 800000 008080 0000FF 00CCFF CCFFFF CCFFCC FFFF99 99CCFF "
           "FF99CC CC99FF FFCC99 3366FF 33CCCC 99CC00 FFCC00 FF9900 FF6600 666699 969696 003366 339966 003300 333300 "
           "993300 993366 333399 333333").split()


def col_num(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def col_letters(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def _txt(s):
    return html.unescape("".join(T.findall(re.sub(r"<rPh.*?</rPh>", "", s, flags=re.S))))


def font_info(xml):
    """(struck, colour) of a <font>/<rPr>: colour None = black/automatic, 'GRAY', 'RRGGBB' or 'theme:N'."""
    struck = bool(STRIKE.search(xml))
    m = re.search(r"<color ([^>]*?)/?>", xml)
    col = None
    if m:
        a = m.group(1)
        rgb = re.search(r'rgb="[0-9A-Fa-f]{2}([0-9A-Fa-f]{6})"', a)
        idx = re.search(r'indexed="(\d+)"', a)
        th = re.search(r'theme="(\d+)"', a)
        if rgb:
            col = rgb.group(1).upper()
        elif idx and int(idx.group(1)) < len(PALETTE):
            col = PALETTE[int(idx.group(1))]
        elif th and th.group(1) != "1":  # theme 1 = dk1, the window text colour
            tint = re.search(r'tint="(-?[\d.]+)"', a)
            col = "theme:%s%s" % (th.group(1), "/%s" % tint.group(1)[:5] if tint else "")
        if col and re.fullmatch(r"[0-9A-F]{6}", col):
            r, g, b = int(col[0:2], 16), int(col[2:4], 16), int(col[4:6], 16)
            if col == "000000":
                col = None
            elif r == g == b and 80 < r < 220:
                col = "GRAY"
    return struck, col


def runs_of(si):
    """[(text, font or None)] — a run with its own rPr uses only it; a bare run inherits the cell font."""
    rs = re.findall(r"<r>(.*?)</r>", si, re.S)
    if not rs:
        return None
    out = []
    for r in rs:
        rpr = re.search(r"<rPr>(.*?)</rPr>", r, re.S)
        out.append((_txt(re.sub(r"<rPr>.*?</rPr>", "", r, flags=re.S)), font_info(rpr.group(1)) if rpr else None))
    return out


class Cell:
    __slots__ = ("row", "col", "runs")

    def __init__(self, row, col, runs):
        self.row, self.col, self.runs = row, col, runs  # runs: [(text, struck, colour)]

    @property
    def ref(self):
        return "[%d,%d]" % (self.row, self.col)  # rev-skills cites [row,col]; the Excel 指摘一覧 converts to A1

    @property
    def text(self):
        return "".join(t for t, _, _ in self.runs)

    @property
    def live(self):
        return "".join(t for t, s, c in self.runs if not s and c != "GRAY")

    def struck(self):
        return any(s and t.strip() for t, s, c in self.runs)

    def gray(self):
        return any((not s) and c == "GRAY" and t.strip() for t, s, c in self.runs)

    def coloured(self):
        return any((not s) and c and c != "GRAY" and t.strip() for t, s, c in self.runs)

    def marked(self, n=60):
        out = []
        for t, s, c in self.runs:
            if not t:
                continue
            if s or c == "GRAY":
                out.append("[-%s-]" % t)
            elif c:
                out.append("{%s|%s}" % (c, t))
            else:
                out.append(t)
        s = "".join(out).replace("-][-", "")
        s = s.replace("\r\n", "\n").replace("\n", "⏎")
        return s if len(s) <= n else s[:n] + "…"


def load_book(path, include_hidden):
    z = zipfile.ZipFile(path)
    try:
        sx = z.read("xl/sharedStrings.xml").decode("utf-8")
    except KeyError:
        sx = ""
    ss = [(_txt(si), runs_of(si)) for si in re.findall(r"<si>(.*?)</si>", sx, re.S)]
    st = z.read("xl/styles.xml").decode("utf-8")
    fonts = [font_info(f) for f in re.findall(r"<font(?:/>|>.*?</font>)", re.search(r"<fonts[^>]*>(.*?)</fonts>", st, re.S).group(1), re.S)]
    bm = re.search(r"<borders[^>]*>(.*?)</borders>", st, re.S)
    borders = [bool(re.search(r'<(?:left|right|bottom)\b[^>]*style="(?!none)', b))
               for b in re.findall(r"<border(?:\s*/>|[ >].*?</border>)", bm.group(1) if bm else "", re.S)]
    xfs = []
    for m in re.finditer(r"<xf ([^>]*?)/?>", re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", st, re.S).group(1)):
        f = re.search(r'fontId="(\d+)"', m.group(1))
        b = re.search(r'borderId="(\d+)"', m.group(1))
        f = int(f.group(1)) if f else 0
        b = int(b.group(1)) if b else 0
        xfs.append((fonts[f] if f < len(fonts) else (False, None), borders[b] if b < len(borders) else False))
    wbx = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    rid = {re.search(r'Id="([^"]+)"', m.group(0)).group(1): re.search(r'Target="([^"]+)"', m.group(0)).group(1)
           for m in re.finditer(r"<Relationship [^>]*>", rels)}
    for m in re.finditer(r"<sheet ([^>]*)/>", wbx):
        a = m.group(1)
        state = (re.search(r'state="([^"]*)"', a) or [None, "visible"])[1]
        name = html.unescape(re.search(r'name="([^"]*)"', a).group(1))
        if state != "visible" and not include_hidden:
            continue
        if SKIP_ALL.search(name):
            continue
        tg = rid[re.search(r'r:id="([^"]+)"', a).group(1)].lstrip("/")
        tg = tg if tg.startswith("xl/") else "xl/" + tg
        if "worksheets/" not in tg:
            continue
        x = z.read(tg).decode("utf-8")
        yield name, state, parse_sheet(z, tg, x, ss, xfs)


def parse_sheet(z, tg, x, ss, xfs):
    cells = defaultdict(dict)  # row -> col -> Cell
    hidden_rows = set()
    border_count = defaultdict(int)
    merges = []
    for mm in re.finditer(r'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', x):
        merges.append((int(mm.group(2)), col_num(mm.group(1)), int(mm.group(4)), col_num(mm.group(3))))
    skip = set()
    for r1, c1, r2, c2 in merges:
        if (r2 - r1 + 1) * (c2 - c1 + 1) <= 200000:
            skip.update((r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) != (r1, c1))
    for rm in re.finditer(r"<row ([^>]*?)(?:/>|>(.*?)</row>)", x, re.S):
        ra = rm.group(1)
        rn = int(re.search(r'\br="(\d+)"', ra).group(1))
        if re.search(r'\bhidden="(?:1|true)"', ra):
            hidden_rows.add(rn)
        for c in re.finditer(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', rm.group(2) or "", re.S):
            col = col_num(c.group(1))
            sm = re.search(r'\bs="(\d+)"', c.group(3))
            xf = xfs[int(sm.group(1))] if sm and int(sm.group(1)) < len(xfs) else ((False, None), False)
            if xf[1] and col <= LAST_COL:
                border_count[rn] += 1
            cb = c.group(4)
            if not cb or (rn, col) in skip:
                continue
            cf = xf[0]
            t = (re.search(r'\bt="(\w+)"', c.group(3)) or [None, "n"])[1]
            v = re.search(r"<v(?: [^>]*)?>(.*?)</v>", cb, re.S)
            if t == "s" and v:
                plain, rs = ss[int(v.group(1))]
            elif t == "inlineStr":
                plain, rs = _txt(cb), runs_of(cb)
            elif v:
                plain, rs = html.unescape(v.group(1)), None
            else:
                continue
            runs = [(plain, cf[0], cf[1])] if rs is None else [(tx, *(own if own is not None else cf)) for tx, own in rs]
            if "".join(r[0] for r in runs).strip():
                cells[rn][col] = Cell(rn, col, runs)
    shape_rows, shape_list = set(), []
    d, f = posixpath.split(tg)
    try:
        rx = z.read(posixpath.join(d, "_rels", f + ".rels")).decode("utf-8")
    except KeyError:
        rx = ""
    for r in re.finditer(r"<Relationship [^>]*>", rx):
        if not re.search(r'Type="[^"]*/drawing"', r.group(0)):
            continue
        t = re.search(r'Target="([^"]+)"', r.group(0)).group(1)
        t = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(d, t))
        try:
            dx = z.read(t).decode("utf-8")
        except KeyError:
            continue  # a dangling drawing relationship (PXJCO130)
        for an in re.finditer(r"<xdr:(twoCellAnchor|oneCellAnchor)\b.*?</xdr:\1>", dx, re.S):
            a = an.group(0)
            fr = re.search(r"<xdr:from>.*?<xdr:row>(\d+)</xdr:row>", a, re.S)
            if not fr:
                continue
            r1 = int(fr.group(1)) + 1
            to = re.search(r"<xdr:to>.*?<xdr:row>(\d+)</xdr:row>\s*<xdr:rowOff>(-?\d+)</xdr:rowOff>", a, re.S)
            if to:
                r2 = int(to.group(1)) + 1
                if int(to.group(2)) <= 0 and r2 > r1:
                    r2 -= 1  # the bottom edge lies on the row's top line: the shape ends one row higher
            else:
                ext = re.search(r'<xdr:ext cx="\d+" cy="(\d+)"', a)
                r2 = r1 + (int(int(ext.group(1)) / 228600) if ext else 0)  # rough: ~18pt rows
            shape_rows.update(range(r1, r2 + 1))
            kind = "pic" if "<xdr:pic>" in a or "<xdr:pic " in a else ("grp" if "<xdr:grpSp>" in a else "sp")
            txt = html.unescape("".join(re.findall(r"<a:t>(.*?)</a:t>", a, re.S)))[:20]
            shape_list.append((r1, r2, kind, txt))
    return {"cells": cells, "hidden": hidden_rows, "borders": border_count, "merges": merges, "shapes": shape_rows,
            "shape_list": shape_list}


# ---------------------------------------------------------------- W12
def w12(name, sh, stats):
    cells, hidden, merges = sh["cells"], sh["hidden"], sh["merges"]
    occ = {}
    for r, cs in cells.items():
        if any(c <= LAST_COL for c in cs):
            occ[r] = "セル"
    for r1, c1, r2, c2 in merges:
        if c1 <= LAST_COL and r2 > r1 and c1 in cells.get(r1, {}):
            for r in range(r1 + 1, r2 + 1):
                occ.setdefault(r, "結合")
    for r, n in sh["borders"].items():
        if n >= TABLE_BORDER_CELLS:
            occ.setdefault(r, "罫線")
    heads = sorted((r, cs[2]) for r, cs in cells.items() if 2 in cs and HEADING.match(cs[2].live))  # struck = deleted
    # a numeral that does not go up restarts a sub-level (帳票設計書 Ⅲ．編集仕様 > 「 Ⅰ．1ﾍﾟｰｼﾞ目」): not a major heading
    major, last = [], 0
    for r, cell in heads:
        n = ROMAN.index(cell.live.strip()[0]) + 1
        if n > last:
            major.append((r, cell))
            last = n
    out = []
    for i, (r, cell) in enumerate(major):
        if i == 0:
            continue
        # shapes that end above the heading close the previous section; a shape that crosses the heading row
        # (a big I/O関連図 frame, a picture beside it on the 3D half) does not
        shp = set()
        crossing = False
        for r1, r2, kind, txt in sh["shape_list"]:
            if r2 < r:
                shp.update(range(r1, r2 + 1))
            elif r1 < r:
                crossing = True
        blank, k, hid = 0, r - 1, 0
        while k > 0 and (k in hidden or (k not in occ and k not in shp)):
            if k in hidden:  # even with text or a shape in it: the reader sees the rows around it as adjacent
                hid += 1
            else:
                blank += 1
            k -= 1
        shape_above = k in shp
        if k not in occ and shape_above:
            occ_k = "図形"
        else:
            occ_k = occ.get(k, "-")
        stats["w12_heads"] += 1
        if blank == 2 or (blank == 1 and shape_above):
            stats["w12_ok"] += 1
            continue
        if blank >= 3:
            verdict = "%d行" % blank
        elif blank == 1:
            verdict = "1行"
        else:
            verdict = "0行(図形の下端を確認)" if shape_above else "0行"
        if hid:
            verdict += "・非表示行%d" % hid
        if crossing:
            verdict += "・図形が見出しにかかる"
        out.append(("W12", name, "[%d,2]" % r, verdict, "直前の行%d=%s%s" % (k, occ_k, "/図形" if shape_above and occ_k != "図形" else ""),
                    cell.text.strip()[:30]))
    return out


# ---------------------------------------------------------------- memos
def memo_cells(row_cells):
    """[(col, text)] of the change memos on one row: any text at col >= DA, or a dated memo anywhere."""
    out = []
    for c, cell in row_cells.items():
        t = cell.text.strip()
        if t and (c > LAST_COL or MEMO_BODY.match(t)):
            out.append((c, t))
    return out


def memo_date(t):
    m = MEMO_DATE.search(t)
    return (int(m.group(1)), int(m.group(2)), int(m.group(3))) if m else None


def row_view(sh):
    """row -> [body cells of the row, incl. a merged anchor above that spans the row], memo rows."""
    cells = sh["cells"]
    span = defaultdict(list)
    for r1, c1, r2, c2 in sh["merges"]:
        if r2 > r1 and c1 <= LAST_COL and c1 in cells.get(r1, {}):
            for r in range(r1 + 1, min(r2, r1 + 50) + 1):
                span[r].append(cells[r1][c1])
    memo = {r: memo_cells(cs) for r, cs in cells.items()}
    memo = {r: m for r, m in memo.items() if m}
    body = {}
    for r in set(cells) | set(span):
        cs = cells.get(r, {})
        mcols = {c for c, _ in memo.get(r, [])}
        b = [cell for c, cell in cs.items() if c <= LAST_COL and c not in mcols] + span.get(r, [])
        if b:
            body[r] = b
    return body, memo


# ---------------------------------------------------------------- W13
def w13(name, sh, body, memo, stats):
    struck_rows = set(r for r, b in body.items() if any(c.struck() for c in b))
    out = []
    if struck_rows and not any(MEMO_DATE.search(t) for ms in memo.values() for _, t in ms):
        # no dated memo on the whole sheet: a 流用新規 sheet (struck = the diff from the copy source, no row memos
        # by design) or an author who never writes memos — not this rule
        stats["nomemo_sheets"] += 1
        return out
    blocks, cur = [], []
    for r in sorted(struck_rows):
        if cur and all(g not in body for g in range(cur[-1] + 1, r)):
            cur.append(r)
            continue
        if cur:
            blocks.append(cur)
        cur = [r]
    if cur:
        blocks.append(cur)
    for b in blocks:
        lo, hi = b[0], b[-1]
        stats["w13_blocks"] += 1
        if any(r in memo for r in range(lo, hi + 1)):
            stats["w13_ok"] += 1
            continue
        refs = []
        for r in b:
            refs.extend(c for c in body[r] if c.struck() and c.row == r)
        if not refs:
            refs = [c for r in b for c in body[r] if c.struck()]
        whole = all(not c.live.strip() for r in b for c in body[r])
        near = [r for r in (lo - 1, hi + 1) if r in memo]
        kind = ("行削除" if whole else "語の削除・変更") + ("・隣接行%sに履歴" % "/".join(map(str, near)) if near else "")
        if all(r in sh["hidden"] for r in b):
            kind += "・【非表示】行"
        cells_s = ",".join(c.ref for c in refs[:8]) + ("…" if len(refs) > 8 else "")
        out.append(("W13", name, "行%d" % lo if lo == hi else "行%d-%d" % (lo, hi), kind, cells_s, refs[0].marked(50)))
    return out


# ---------------------------------------------------------------- W14
TOKEN_TAIL = re.compile(r"([A-Za-z0-9]+|[①-⑳])\s*$")
TOKEN_HEAD = re.compile(r"\s*([A-Za-z0-9]+|[①-⑳])")
SHAPES = [re.compile(p) for p in (r"[A-Z]\d?", r"[①-⑳]", r"\d+", r"[A-Za-z]{2,}")]


def replace_black(cell):
    """True when a struck run is directly followed by black live text of the same shape — `[-D-]C`, `[-②-]①`,
    `[-40-]150`, `[-LEFT-]INNER`: the new token was typed in black. A struck prefix of a longer word
    (`[-S-]XJZ7013`) is a deletion, not a replacement."""
    rs = [(t, s or c == "GRAY", c) for t, s, c in cell.runs if t]
    for i in range(len(rs) - 1):
        t, dead, _ = rs[i]
        t2, dead2, c2 = rs[i + 1]
        if dead and t.strip() and not dead2 and c2 is None and t2.strip():
            a, b = TOKEN_TAIL.search(t), TOKEN_HEAD.match(t2)
            if a and b and any(p.fullmatch(a.group(1)) and p.fullmatch(b.group(1)) for p in SHAPES):
                return True
    return False


HEADERISH = re.compile(r"^(No\.?|項番|取得項目|検索条件|結合条件.*|ｿｰﾄ順|参照ｴﾝﾃｨﾃｨ|ﾊﾟﾗﾒｰﾀ|引数|項目名|取得件数|特記事項|集約条件)$")


def row_black_ok(x, rows_same_date):
    """A row-black row is kept only when it looks like a sibling of coloured rows of the same memo: rows within
    ±5 with the same memo date are coloured in columns where this row has text — and the row is not a numbered
    table row (renumbering after an insert/delete is typed in black by every author) nor a table header."""
    b = [c for c in x["body"] if c.live.strip()]
    first = min(b, key=lambda c: c.col)
    if re.fullmatch(r"\s*[0-9０-９]+\s*", first.live) or HEADERISH.match(first.live.strip()):
        return False
    sib_cols = set()
    for y in rows_same_date:
        if y is not x and y["state"] == "coloured" and abs(y["row"] - x["row"]) <= 5 and y["sheet"] == x["sheet"]:
            sib_cols.update(c.col for c in y["body"] if c.coloured())
    x["hits"] = [c for c in b if c.col in sib_cols]
    return bool(x["hits"])


def w14_collect(name, sh, body, memo):
    recs = []
    for r, ms in memo.items():
        b = body.get(r)
        if not b or not any(c.text.strip() for c in b):
            continue
        coloured = any(c.coloured() for c in b)
        struck = any(c.struck() for c in b)
        rb = [c for c in b if not c.coloured() and replace_black(c)]
        for mc, mt in ms:
            d = memo_date(mt)
            if not d or REVERT.search(mt):
                continue
            acts = set(ACTION.findall(mt))
            if acts == {"削除"}:
                continue
            if rb:
                state = "replace-black"
            elif coloured:
                state = "coloured"
            elif struck:
                state = "neutral"
            elif acts & {"変更", "追加", "修正", "訂正", "記載"}:
                state = "row-black"
            else:
                state = "neutral"
            recs.append({"sheet": name, "row": r, "date": d, "memo": mt, "state": state, "rb": rb, "body": b,
                         "hidden": r in sh["hidden"]})
    return recs


def unmemoed_changes(body, memo):
    return {r for r, b in body.items() if r not in memo and any(c.struck() or c.coloured() for c in b)}


def w14(recs, unmemo):
    by_date = defaultdict(dict)
    for x in recs:
        if x["state"] == "neutral":
            continue
        k = (x["sheet"], x["row"])
        prev = by_date[x["date"]].get(k)
        if not prev or prev["state"] != "coloured":
            by_date[x["date"]][k] = x
    out, seen = [], set()
    for d, rows in by_date.items():
        ncol = sum(1 for x in rows.values() if x["state"] == "coloured")
        n = len(rows)
        if ncol < 2 or ncol < 0.6 * n:
            continue
        per_sheet = defaultdict(lambda: [0, 0])
        for (s, r), x in rows.items():
            per_sheet[s][1] += 1
            per_sheet[s][0] += x["state"] == "coloured"
        for (s, r), x in sorted(rows.items()):
            if x["state"] == "coloured" or (s, r) in seen:
                continue
            c, t = per_sheet[s]
            if t >= 3 and c < 0.5 * t:
                continue
            if x["state"] == "row-black" and (any(abs(u - r) <= 2 for u in unmemo.get(s, ()))
                                              or not row_black_ok(x, list(rows.values()))):
                continue
            seen.add((s, r))
            hits = x["rb"] if x["state"] == "replace-black" else sorted(x["hits"], key=lambda c0: c0.col)[:8]
            out.append(("W14", s, "行%d" % r, x["state"] + ("・【非表示】行" if x["hidden"] else ""), ",".join(c0.ref for c0 in hits),
                        "%s ／ %d/%d/%d の色付き %d/%d行 ／ %s" % (hits[0].marked(40), *d, ncol, n, x["memo"][:30].replace("\n", " "))))
    return out


def scan(path, include_hidden=False, stats=None):
    res, recs, unmemo, sheets = [], [], {}, 0
    stats = stats if stats is not None else defaultdict(int)
    for name, state, sh in load_book(path, include_hidden):
        if state != "visible" and LEFTOVER.search(name.strip()):
            continue
        sheets += 1
        tag = name if state == "visible" else "【非表示】" + name
        res.extend(w12(tag, sh, stats))
        if SKIP_MARK.search(name):
            continue
        body, memo = row_view(sh)
        res.extend(w13(tag, sh, body, memo, stats))
        recs.extend(w14_collect(tag, sh, body, memo))
        unmemo[tag] = unmemoed_changes(body, memo)
    for x in recs:
        stats["w14_" + x["state"]] += 1
    res.extend(w14(recs, unmemo))
    return res, sheets


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("out")
    ap.add_argument("--hidden", action="store_true")
    ap.add_argument("--tsv", action="store_true")
    a = ap.parse_args()
    res, n = scan(a.xlsx, a.hidden)
    order = {"W12": 0, "W13": 1, "W14": 2}
    res.sort(key=lambda x: (order[x[0]], x[1], int(re.search(r"\d+", x[2]).group(0))))
    with open(a.out, "w", encoding="utf-8", newline="") as f:
        if not a.tsv:
            cnt = {k: sum(1 for x in res if x[0] == k) for k in order}
            f.write("# %s — %d sheet(s); candidates W12 %d, W13 %d, W14 %d\n" % (a.xlsx, n, cnt["W12"], cnt["W13"], cnt["W14"]))
        for x in res:
            f.write("\t".join(x) + "\n")
    print("%s: %d candidate(s)" % (a.out, len(res)))


if __name__ == "__main__":
    main()
