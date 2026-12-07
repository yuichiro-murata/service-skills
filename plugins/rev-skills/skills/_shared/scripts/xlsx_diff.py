"""Diff two versions of one design-doc workbook, aligning rows by content (for rev-followup-check).

usage: python xlsx_diff.py <old.xlsx> <new.xlsx> <out.txt> [--sheets REGEX] [--skip-formulas] [--no-bands]
                            [--ignore-cols EB-EZ,FA] [--grep REGEX]

Reads both files straight from the zip (never opens them in Excel, never saves). Per sheet, rows are
aligned with difflib on their whole content, so an inserted or deleted row does not turn every row
below it into a "change". Hidden sheets are included (their state is shown). Output:

    # summary: per sheet, rows changed / added / removed / merge changes, and the total of diff lines
    ### <sheet> (<old state> -> <new state>)          sheets added / removed are listed too
    ~ r<old> -> r<new>                                a row present in both versions, changed
        <A1>: OLD: <text>
              NEW: <text>
    - r<old>: <A1>=<text> | ...                       a row only in the old version (deleted / moved)
    + r<new>: <A1>=<text> | ...                       a row only in the new version (inserted / moved)
    merge- <range> (old <range>) / merge+ <range>     a merge whose shape changed (one that only moved with
                                                      its rows is not listed; one on a + / - row is counted
                                                      in "merge (N more came or went with ...)")
    merge± a removed / b added, rows .., columns ..   over 20 in a sheet: one line per cluster of rows
    merge± ... on empty cells ...: blank-area layout  merges whose anchor cell is empty, one line per sheet
    shape- r<old>: <text> / shape+ r<new>: <text>     text of shapes / text boxes / flowchart boxes (drawings)
                                                      whose text changed (r = the row the shape is anchored at)

A 更新条件表 sheet holds two tables side by side — the update table (B-AY, with margin memos at DA-) and
the 取得条件 panel (BB-CZ) — that shift independently; its panel is diffed as its own section
"<sheet> [取得条件 BB-CZ]" (--no-bands turns that off). --skip-formulas leaves out formula cells: a
ledger such as 04.ﾒｯｾｰｼﾞ管理 has TODAY() columns whose cached values change on every save — with it, 04
went from 626 s / 7,705 lines to 1.3 s / 18 lines (2026-12-07). To look at the IDs the program uses only:
--grep "XJC-000052|SJC-000402" keeps the rows with a matching cell (merges and shapes are then skipped);
--ignore-cols drops generated columns (82.画面項目辞書's SQL column, whose date changes on every
regeneration).

Text notation: [-text-] = struck-through or gray text (dead in this project: the designers delete by
striking); {RRGGBB|text} = text in a colour other than black/automatic (revisions are written in red,
FF0000; other people use blue 0000FF or green 00B050). Only explicit RGB colours are seen; theme colours
read as plain text. Cell line breaks are shown as " // ". Header dates (更新日, as Excel serials) and
margin memos (col >= DA) are diffed like any other cell; the reader decides what matters.
"""
import argparse, bisect, difflib, html, posixpath, re, zipfile
from collections import Counter
from openpyxl.utils import get_column_letter

# The workbook is read straight from the zip (the same live rules as xlsx_zip.py / live_dump.py), not
# through openpyxl: a rich-text openpyxl load of PXJCO161 (9 MB), twice, took 9.5 minutes.
T = re.compile(r"<t[^>]*>(.*?)</t>", re.S)
STRIKE = re.compile(r'<strike(?! val="(?:0|false)")')
COLOR = re.compile(r'<color [^>]*rgb="[0-9A-Fa-f]{2}([0-9A-Fa-f]{6})"')


def _txt(s):
    return html.unescape("".join(T.findall(re.sub(r"<rPh.*?</rPh>", "", s, flags=re.S))))


def _col(letters):
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def _font(xml):
    """(struck, rgb or None) of a <font> or <rPr> element."""
    m = COLOR.search(xml)
    return bool(STRIKE.search(xml)), (m.group(1).upper() if m else None)


def _gray(h):
    if not h:
        return False
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r == g == b and 80 < r < 220


def _mark(text, struck, rgb):
    if not text:
        return ""
    if struck or _gray(rgb):
        return "[-" + text + "-]"
    if rgb and rgb != "000000":
        return "{%s|%s}" % (rgb, text)
    return text


def _tidy(s):
    """Join neighbouring runs of the same marking: [-a-][-b-] -> [-ab-], {FF0000|a}{FF0000|b} -> {FF0000|ab}."""
    s = s.replace("-][-", "")
    prev = None
    while prev != s:
        prev, s = s, re.sub(r"\{([0-9A-F]{6})\|([^{}]*)\}\{\1\|", r"{\1|\2", s)
    return s


def _runs(si):
    """[(text, own_font or None)] — a run with its own <rPr> uses only that; a bare run inherits the cell font."""
    out = []
    for r in re.findall(r"<r>(.*?)</r>", si, re.S):
        rpr = re.search(r"<rPr>(.*?)</rPr>", r, re.S)
        out.append((_txt(re.sub(r"<rPr>.*?</rPr>", "", r, flags=re.S)), _font(rpr.group(1)) if rpr else None))
    return out


def _render(entry, cell_font):
    plain, runs = entry
    if not runs:
        return _mark(plain, *cell_font)
    return _tidy("".join(_mark(t, *(own if own is not None else cell_font)) for t, own in runs))


def _shapes(z, sheet_path):
    """[(anchor row, marked text)] of the shapes with text in the sheet's drawing(s)."""
    d, f = posixpath.split(sheet_path)
    try:
        rx = z.read(posixpath.join(d, "_rels", f + ".rels")).decode("utf-8")
    except KeyError:
        return []
    out = []
    for m in re.finditer(r"<Relationship [^>]*>", rx):
        if not re.search(r'Type="[^"]*/drawing"', m.group(0)):
            continue
        tg = re.search(r'Target="([^"]+)"', m.group(0)).group(1)
        tg = tg.lstrip("/") if tg.startswith("/") else posixpath.normpath(posixpath.join(d, tg))
        try:
            dx = z.read(tg).decode("utf-8")
        except KeyError:
            continue
        for an in re.finditer(r"<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b.*?</xdr:\1>", dx, re.S):
            a = an.group(0)
            fr = re.search(r"<xdr:from>.*?<xdr:row>(\d+)</xdr:row>", a, re.S)
            row = int(fr.group(1)) + 1 if fr else 0
            for sp in re.finditer(r"<xdr:sp\b.*?</xdr:sp>", a, re.S):
                paras = []
                for para in re.finditer(r"<a:p\b[^>]*>(.*?)</a:p>", sp.group(0), re.S):
                    runs = []
                    for r in re.finditer(r"<a:r>(.*?)</a:r>", para.group(1), re.S):
                        rpr = re.search(r"<a:rPr\b([^>]*)(?:/>|>(.*?)</a:rPr>)", r.group(1), re.S)
                        struck = bool(rpr and re.search(r'strike="(?:sng|dbl)Strike"', rpr.group(1)))
                        cm = rpr and rpr.group(2) and re.search(r'<a:srgbClr val="([0-9A-Fa-f]{6})"', rpr.group(2))
                        t = html.unescape("".join(re.findall(r"<a:t>(.*?)</a:t>", r.group(1), re.S)))
                        runs.append(_mark(t, struck, cm.group(1).upper() if cm else None))
                    paras.append(_tidy("".join(runs)))
                txt = " // ".join(p for p in paras if p)
                if txt.strip():
                    out.append((row, txt))
    return out


def load(path, sheet_re, skip_formulas=False):
    """{sheet: (rows {r: {c: marked text}}, merges {(c1, r1, c2, r2)}, state, shapes [(row, text)])}."""
    z = zipfile.ZipFile(path)
    try:
        sx = z.read("xl/sharedStrings.xml").decode("utf-8")
    except KeyError:
        sx = ""
    ss = [(_txt(si), _runs(si)) for si in re.findall(r"<si>(.*?)</si>", sx, re.S)]
    st = z.read("xl/styles.xml").decode("utf-8")
    fonts_xml = re.search(r"<fonts[^>]*>(.*?)</fonts>", st, re.S).group(1)
    fonts = [_font(f) for f in re.findall(r"<font(?:/>|>.*?</font>)", fonts_xml, re.S)]
    xfs = []
    for m in re.finditer(r"<xf ([^>]*?)/?>", re.search(r"<cellXfs[^>]*>(.*?)</cellXfs>", st, re.S).group(1)):
        f = re.search(r'fontId="(\d+)"', m.group(1))
        f = int(f.group(1)) if f else 0
        xfs.append(fonts[f] if f < len(fonts) else (False, None))
    wbx = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    rid = {re.search(r'Id="([^"]+)"', m.group(0)).group(1): re.search(r'Target="([^"]+)"', m.group(0)).group(1)
           for m in re.finditer(r"<Relationship [^>]*>", rels)}
    out = {}
    for m in re.finditer(r"<sheet ([^>]*)/>", wbx):
        a = m.group(1)
        state = (re.search(r'state="([^"]*)"', a) or [None, "visible"])[1]
        name = html.unescape(re.search(r'name="([^"]*)"', a).group(1))
        if sheet_re and not sheet_re.search(name):
            continue
        tg = rid[re.search(r'r:id="([^"]+)"', a).group(1)].lstrip("/")
        tg = tg if tg.startswith("xl/") else "xl/" + tg
        x = z.read(tg).decode("utf-8")
        merges, skip = set(), set()
        for mm in re.finditer(r'<mergeCell ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', x):
            c1, r1, c2, r2 = _col(mm.group(1)), int(mm.group(2)), _col(mm.group(3)), int(mm.group(4))
            merges.add((c1, r1, c2, r2))
            if (r2 - r1 + 1) * (c2 - c1 + 1) <= 200000:  # non-anchor cells can hold stale values: skip them
                skip.update((r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) != (r1, c1))
        rows = {}
        for c in re.finditer(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', x, re.S):
            body = c.group(4)
            if not body:
                continue
            row, col = int(c.group(2)), _col(c.group(1))
            if (row, col) in skip or (skip_formulas and "<f" in body):
                continue
            sm = re.search(r's="(\d+)"', c.group(3))
            cf = xfs[int(sm.group(1))] if sm and int(sm.group(1)) < len(xfs) else (False, None)
            t = (re.search(r't="(\w+)"', c.group(3)) or [None, "n"])[1]
            v = re.search(r"<v(?: [^>]*)?>(.*?)</v>", body, re.S)
            if t == "s" and v:
                txt = _render(ss[int(v.group(1))], cf)
            elif t == "inlineStr":
                txt = _render((_txt(body), _runs(body)), cf)
            elif v:
                txt = _mark(html.unescape(v.group(1)), *cf)
            else:
                continue
            txt = txt.replace("\r\n", "\n").replace("\r", "\n").replace("\n", " // ")
            if txt.strip():
                rows.setdefault(row, {})[col] = txt
        out[name] = (rows, merges, state, _shapes(z, tg))
    return out


def colset(spec):
    """'EB-EZ,FA' -> {column numbers}."""
    out = set()
    for part in spec.split(","):
        a, _, b = part.strip().upper().partition("-")
        out.update(range(_col(a), _col(b or a) + 1))
    return out


def band(sheet, lo, hi, inside):
    """The part of a sheet whose columns are (inside) or are not (not inside) within lo..hi."""
    rows, merges, state, shapes = sheet
    keep = (lambda c: lo <= c <= hi) if inside else (lambda c: not lo <= c <= hi)
    r2 = {}
    for r, cells in rows.items():
        cc = {c: t for c, t in cells.items() if keep(c)}
        if cc:
            r2[r] = cc
    return r2, {m for m in merges if keep(m[0])}, state, ([] if inside else shapes)


def sig(cells):
    return " | ".join("%s=%s" % (get_column_letter(k), cells[k]) for k in sorted(cells))


def row_sim(a, b):
    """Similarity of two rows given as {col: text}: identical cells count 1, a cell of the same column
    with similar text counts its text ratio, over the larger number of cells. Column-aware, so a margin
    memo moved to the row above does not outweigh the row's own content (PSJCO301 更新条件表 [57]/[58])."""
    if not a or not b:
        return 0.0
    score = 0.0
    for col in set(a) & set(b):
        if a[col] == b[col]:
            score += 1
        else:
            sm = difflib.SequenceMatcher(None, a[col], b[col], autojunk=False)
            if sm.real_quick_ratio() >= 0.3 and sm.quick_ratio() >= 0.3:
                score += sm.ratio()
    small, big = (a, b) if len(a) <= len(b) else (b, a)
    if all(big.get(c) == t for c, t in small.items()):
        return max(0.6, score / max(len(a), len(b)))  # cells only added or only removed: same row, edited
    return score / max(len(a), len(b))


def pair_rows(A, B, floor=0.34):
    """Monotonic best pairing of the old rows A with the new rows B ({col: text} each) inside one
    replaced block (a pair below floor stays unpaired: shown as - / +). Pairing by position instead
    mis-pairs a block where a row was inserted above an edited one."""
    n, m = len(A), len(B)
    if n * m > 40000:  # a huge block: fall back to position
        return [(k, k) for k in range(min(n, m))]
    sim = [[row_sim(A[i], B[j]) for j in range(m)] for i in range(n)]
    dp = [[0.0] * (m + 1) for _ in range(n + 1)]
    for i in range(1, n + 1):
        for j in range(1, m + 1):
            best = max(dp[i - 1][j], dp[i][j - 1])
            if sim[i - 1][j - 1] >= floor:
                best = max(best, dp[i - 1][j - 1] + sim[i - 1][j - 1])
            dp[i][j] = best
    out, i, j = [], n, m
    while i > 0 and j > 0:
        if sim[i - 1][j - 1] >= floor and dp[i][j] == dp[i - 1][j - 1] + sim[i - 1][j - 1]:
            out.append((i - 1, j - 1)); i -= 1; j -= 1
        elif dp[i][j] == dp[i - 1][j]:
            i -= 1
        else:
            j -= 1
    return out[::-1]


def rng(t):
    return "%s%d:%s%d" % (get_column_letter(t[0]), t[1], get_column_letter(t[2]), t[3])


def diff_sheet(name, a, b, w):
    ra, ma, sa, pa = a
    rb, mb, sb, pb = b
    oa, ob = sorted(ra), sorted(rb)
    la, lb = [sig(ra[r]) for r in oa], [sig(rb[r]) for r in ob]
    rowmap = {}
    added, removed = set(), set()  # new rows shown as +, old rows shown as -
    body = []
    n_chg = n_add = n_del = 0
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, la, lb, autojunk=False).get_opcodes():
        if tag == "equal":
            for k in range(i2 - i1):
                rowmap[oa[i1 + k]] = ob[j1 + k]
            continue
        pairs = pair_rows([ra[r] for r in oa[i1:i2]], [rb[r] for r in ob[j1:j2]]) if tag == "replace" else []
        paired_o = {i for i, _ in pairs}
        paired_n = {j for _, j in pairs}
        events = []  # keep the output in row order of the new version
        for i, j in pairs:
            ro, rn = oa[i1 + i], ob[j1 + j]
            rowmap[ro] = rn
            co, cn = ra[ro], rb[rn]
            lines = []
            for col in sorted(set(co) | set(cn)):
                if co.get(col) != cn.get(col):
                    lines.append("    %s%d: OLD: %s\n          NEW: %s" % (get_column_letter(col), rn, co.get(col), cn.get(col)))
            events.append((rn, 1, "~ r%d -> r%d\n%s" % (ro, rn, "\n".join(lines))))
            n_chg += 1
        for i in range(i2 - i1):
            if i not in paired_o:
                events.append((ob[j1] if j1 < len(ob) else oa[i1 + i], 0, "- r%d: %s" % (oa[i1 + i], la[i1 + i])))
                removed.add(oa[i1 + i])
                n_del += 1
        for j in range(j2 - j1):
            if j not in paired_n:
                events.append((ob[j1 + j], 2, "+ r%d: %s" % (ob[j1 + j], lb[j1 + j])))
                added.add(ob[j1 + j])
                n_add += 1
        body.extend(e[2] for e in sorted(events, key=lambda e: (e[0], e[1])))

    # Merges. Only rows with text are aligned above, so a merge on an empty row is placed by the nearest
    # aligned row above it AND by the nearest one below it; a merge found at either place in the new
    # version is unchanged (merges on aligned rows are matched first, so a shrunk block does not let an
    # empty row take its neighbour's place). A merge on a row shown as + or - (or on an empty row inside
    # such a block) came or went with that row and is only counted. Of the rest, a shape (columns, height,
    # anchor text) whose count is the same in both versions only moved (55 rows inserted into
    # 更新条件表(TXJCM006) of PXJCO161 otherwise produced 400 false merge lines). Changed merges with an
    # empty anchor are collapsed to one line per sheet: they are blank-area layout, not content.
    keys = sorted(rowmap)

    def cands(r):
        if r in rowmap:
            return [rowmap[r]]
        i = bisect.bisect_left(keys, r)
        out = []
        if i > 0:
            out.append(rowmap[keys[i - 1]] + (r - keys[i - 1]))
        if i < len(keys):
            out.append(rowmap[keys[i]] - (keys[i] - r))
        return out or [r]

    def in_block(r, order, marked):
        i = bisect.bisect_right(order, r)
        return i > 0 and order[i - 1] in marked

    def key(t, rows):
        c1, r1, c2, r2 = t
        return (c1, c2, r2 - r1, rows.get(r1, {}).get(c1))

    left = set(mb)
    gone = []
    for t in sorted(ma, key=lambda t: (t[1] not in rowmap, t[1], t[0])):
        h = t[3] - t[1]
        hits = [u for u in ((t[0], r, t[2], r + h) for r in cands(t[1])) if u in left]
        if hits:
            left.discard(hits[0])
        else:
            r = cands(t[1])[0]
            gone.append((t, (t[0], r, t[2], r + h)))
    with_rows = sum(1 for t, _ in gone if in_block(t[1], oa, removed)) + sum(1 for t in left if in_block(t[1], ob, added))
    gone = [(t, u) for t, u in gone if not in_block(t[1], oa, removed)]
    left = {t for t in left if not in_block(t[1], ob, added)}
    ka, kb = Counter(key(t, ra) for t, _ in gone), Counter(key(t, rb) for t in left)
    mdel = sorted(((t, u) for t, u in gone if ka[key(t, ra)] != kb[key(t, ra)]), key=lambda x: (x[1][1], x[1][0]))
    madd = sorted((t for t in left if kb[key(t, rb)] != ka[key(t, rb)]), key=lambda t: (t[1], t[0]))
    blank_d = [u for t, u in mdel if key(t, ra)[3] is None]
    blank_a = [t for t in madd if key(t, rb)[3] is None]
    named = [("-", u, t) for t, u in mdel if key(t, ra)[3] is not None] +             [("+", t, None) for t in madd if key(t, rb)[3] is not None]
    if len(named) <= 20:
        for sign, u, t in named:
            body.append("merge%s %s%s" % (sign, rng(u), " (old %s)" % rng(t) if t else ""))
    else:
        # Many: a region was re-laid out (e.g. a side-by-side block shifted against the table beside it,
        # 更新条件表(TXJCM006) of PXJCO161); one line per cluster of rows, the row diffs show the content.
        named.sort(key=lambda x: (x[1][1], x[1][0]))
        groups = [[named[0]]]
        for x in named[1:]:
            if x[1][1] - max(g[1][3] for g in groups[-1]) <= 3:
                groups[-1].append(x)
            else:
                groups.append([x])
        for g in groups:
            body.append("merge± %d removed / %d added, rows %d-%d, columns %s-%s (new numbering): region re-laid out" % (
                sum(1 for x in g if x[0] == "-"), sum(1 for x in g if x[0] == "+"),
                min(x[1][1] for x in g), max(x[1][3] for x in g),
                get_column_letter(min(x[1][0] for x in g)), get_column_letter(max(x[1][2] for x in g))))
    if blank_d or blank_a:
        rs = [u[1] for u in blank_d] + [t[1] for t in blank_a]
        body.append("merge± %d removed / %d added on empty cells, rows %d-%d (new numbering): blank-area layout"
                    % (len(blank_d), len(blank_a), min(rs), max(rs)))
    if with_rows:
        body.append("merge (%d more came or went with the + / - rows above)" % with_rows)
    ca, cb = Counter(t for _, t in pa), Counter(t for _, t in pb)
    n_shape = 0
    for r, t in sorted(pa):
        if ca[t] > cb[t]:
            body.append("shape- r%d: %s" % (r, t)); ca[t] -= 1; n_shape += 1
    ca = Counter(t for _, t in pa)
    for r, t in sorted(pb):
        if cb[t] > ca[t]:
            body.append("shape+ r%d: %s" % (r, t)); cb[t] -= 1; n_shape += 1
    if body or sa != sb:
        w.append("### %s (%s -> %s)" % (name, sa, sb))
        w.extend(body)
        w.append("")
    return n_chg, n_add, n_del, len(mdel) + len(madd), n_shape, sum(x.count("\n") + 1 for x in body)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("old")
    ap.add_argument("new")
    ap.add_argument("out")
    ap.add_argument("--sheets")
    ap.add_argument("--skip-formulas", action="store_true")
    ap.add_argument("--no-bands", action="store_true")
    ap.add_argument("--ignore-cols")
    ap.add_argument("--grep")
    a = ap.parse_args()
    sre = re.compile(a.sheets) if a.sheets else None
    old, new = load(a.old, sre, a.skip_formulas), load(a.new, sre, a.skip_formulas)
    if a.ignore_cols or a.grep:
        ic = colset(a.ignore_cols) if a.ignore_cols else set()
        g = re.compile(a.grep) if a.grep else None
        for d in (old, new):
            for s, (rows, merges, state, shapes) in list(d.items()):
                r2 = {}
                for r, cells in rows.items():
                    cc = {c: t for c, t in cells.items() if c not in ic}
                    if cc and (not g or any(g.search(t) for t in cc.values())):
                        r2[r] = cc
                d[s] = (r2, set() if g else {m for m in merges if m[0] not in ic}, state, [] if g else shapes)
    if not a.no_bands:  # 更新条件表: the 取得条件 panel BB-CZ (54-104) beside the update table
        for s in [s for s in old if s.startswith("更新条件表") and s in new]:
            if any(54 <= c <= 104 for x in (old, new) for cells in x[s][0].values() for c in cells):
                for d in (old, new):
                    d[s + " [取得条件 BB-CZ]"] = band(d[s], 54, 104, True)
                    d[s] = band(d[s], 54, 104, False)
    body, summ = [], []
    total = 0
    for s in list(old) + [s for s in new if s not in old]:
        if s not in new:
            body.append("### REMOVED SHEET %s\n" % s); summ.append("%s: removed" % s); continue
        if s not in old:
            body.append("### ADDED SHEET %s (%s)" % (s, new[s][2]))
            body.extend("+ r%d: %s" % (r, sig(new[s][0][r])) for r in sorted(new[s][0]))
            body.append("")
            summ.append("%s: added (%d rows)" % (s, len(new[s][0]))); total += len(new[s][0]); continue
        chg, add, dele, mg, shp, nlines = diff_sheet(s, old[s], new[s], body)
        if chg or add or dele or mg or shp or old[s][2] != new[s][2]:
            summ.append("%s: changed %d / added %d / removed %d rows, merges %d%s%s" % (
                s, chg, add, dele, mg, ", shapes %d" % shp if shp else "",
                "" if old[s][2] == new[s][2] else ", state %s->%s" % (old[s][2], new[s][2])))
            total += nlines
    with open(a.out, "w", encoding="utf-8") as f:
        f.write("# summary: %d sheet(s) differ, %d diff line(s)\n" % (len(summ), total))
        for x in summ:
            f.write("#   %s\n" % x)
        f.write("\n" + "\n".join(body) + "\n")
    print("written %s: %d sheet(s) differ, %d diff line(s)" % (a.out, len(summ), total))


if __name__ == "__main__":
    main()
