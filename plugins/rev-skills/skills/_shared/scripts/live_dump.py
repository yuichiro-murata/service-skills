"""Live dump of a design-doc workbook with openpyxl (the validated fallback / standalone route).

Writes, into OUT_DIR, one <prefix>_<sheet>.txt per dumped sheet in the shared-dump format
([row,col]=value tokens, " | " separated, one line per row, empty cells skipped), with struck and
gray content removed and partially-struck cells reduced to their live text, plus
_DELETED_DIGEST.txt (one line per removed/partial cell: "<sheet> [r,c] DEL|GRAY|PART: text") and
_HIDDEN.txt (hidden sheets, and the hidden rows/columns of every dumped sheet that hold live text).
With --prefix the two files are _DELETED_DIGEST_<prefix>.txt / _HIDDEN_<prefix>.txt, so several
masters can share one folder; still prefer one out_dir per master. Non-anchor cells of merged ranges
are always empty (openpyxl), which is the live view. Skips 詳細設計* sheets (records their size;
--include-detail dumps them). Hidden sheets are skipped unless --hidden: pass --hidden for the
workbook under review (hidden sheets are in scope there, reported as 【非表示】), never for a master.
--max-col N drops columns beyond N (wide registries such as 04.ﾒｯｾｰｼﾞ管理 run to ~800 KB per sheet
otherwise).

What a sheet holds is kept in ~/.claude/skills/_cache/live-dumps, so the next dump of the same file (any --sheets / --prefix /
--max-col, any session) is written from there in about a second. Reused only while the file's path, mtime and size, this script and
the openpyxl version are all unchanged; deleting that folder is safe, --no-cache ignores it, --warm only fills it.

usage: python live_dump.py <workbook.xlsx> <out_dir> [--prefix P] [--sheets REGEX] [--hidden] [--max-col N]
"""
import argparse, contextlib, datetime, gc, hashlib, json, os, re, sys, time, warnings
import openpyxl
from openpyxl.cell.rich_text import CellRichText, TextBlock
warnings.filterwarnings("ignore")

def fast_load(path):
    """load_workbook without the two steps no text/font/merge scan needs, for the same cells in a fraction of the time
    (PSJCO308 88 s -> ~20 s; output byte-identical, checked 2026-12-23):
    - redrawing the borders of every merged range (~80 % of the load on these merge-heavy books). The empty MergedCells
      that step also makes are kept: they set max_row/max_column;
    - reading pictures and charts. This also opens the books openpyxl refuses over a dangling drawing (PXJCO130,
      "There is no item named 'xl/drawings/NULL'").
    READING ONLY - never save a workbook loaded this way: its pictures and merged borders are gone."""
    import openpyxl.reader.excel as rx
    from openpyxl.cell.cell import MergedCell
    from openpyxl.worksheet.merge import MergedCellRange
    def fill_only(self):
        cells = self.ws._cells
        for row, col in self.cells:
            if (row, col) not in cells: cells[(row, col)] = MergedCell(self.ws, row=row, column=col)
    def refuse(*a, **k): raise RuntimeError("fast_load workbook: read only, never save")
    fmt0, img0, on = MergedCellRange.format, rx.find_images, gc.isenabled()
    MergedCellRange.format, rx.find_images = fill_only, (lambda archive, path: ([], []))
    gc.disable()                                  # millions of long-lived cells: collecting them again and again finds nothing
    try:
        wb = openpyxl.load_workbook(path, data_only=True, rich_text=True)
    finally:
        MergedCellRange.format, rx.find_images = fmt0, img0
        if on: gc.enable()
    wb.save = refuse
    return wb

def is_gray(color):
    try:
        if color is None or color.type != "rgb" or not color.rgb: return False
        h = str(color.rgb)[-6:]
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return r == g == b and 80 < r < 220
    except Exception:
        return False

def fmt(v):
    if isinstance(v, datetime.datetime):
        d = v - datetime.datetime(1899, 12, 30); n = d.days + d.seconds / 86400
        return str(int(n)) if n == int(n) else repr(n)
    if isinstance(v, float) and v == int(v): return str(int(v))
    return str(v)

def classify(c):
    """-> (live_text or None, kind or None, removed_text or None)"""
    v = c.value
    if v is None: return None, None, None
    cf = c.font
    struck = bool(cf and cf.strike); gray = bool(cf and is_gray(cf.color))
    if isinstance(v, CellRichText):
        # Strikethrough is judged per run; gray only for the cell as a whole. Measured 2026-10-07 on the
        # 122 工程管理 PHASE workbooks: partly-gray text inside a cell is never a deletion marker — all 205
        # cases are pasted SQL with editor syntax colouring (gray operators, PSJCO308 GSJC308A [451-456,61]),
        # and dropping those runs corrupted the SQL. A cell whose every unstruck run is gray is GRAY.
        live = ""; raw = ""; all_gray = True
        for part in v:
            if isinstance(part, TextBlock):          # its own rPr fully overrides the cell font
                f = part.font; t = part.text
                dead = bool(f and f.strike); g = bool(f and is_gray(f.color))
            else:                                    # bare str inherits the cell font
                t = part; dead = struck; g = gray
            raw += t
            if not dead:
                live += t
                if t.strip() and not g: all_gray = False
        if not live.strip():
            return None, "DEL", raw
        if all_gray:
            return None, "GRAY", raw
        if live != raw:
            return live, "PART", f"raw='{raw}' live='{live}'"
        return live, None, None
    s = fmt(v)
    if not s.strip(): return None, None, None
    if struck: return None, "DEL", s
    if gray: return None, "GRAY", s
    return s, None, None

def _ranges(nums):
    out = []; s = sorted(nums); lo = prev = s[0]
    for x in s[1:] + [None]:
        if x is not None and x == prev + 1: prev = x; continue
        out.append(str(lo) if lo == prev else f"{lo}-{prev}")
        if x is not None: lo = prev = x
    return ",".join(out)

def scan_sheet(ws):
    """every cell that holds text, live or removed, in reading order, plus the hidden rows/columns among them"""
    hrows = {r for r, d in ws.row_dimensions.items() if d.hidden}
    hcols = set()
    for d in ws.column_dimensions.values():
        if d.hidden and d.min and d.max and d.max - d.min < 2000: hcols.update(range(d.min, d.max + 1))
    cells = []
    for r, c in sorted(k for k, x in ws._cells.items() if x.value is not None):   # stored cells only: some sheets claim 1,048,569 rows
        live, kind, removed = classify(ws._cells[r, c])
        if live is not None or kind: cells.append([r, c, live, kind, removed])
    return {"cells": cells, "hrows": sorted({x[0] for x in cells} & hrows), "hcols": sorted({x[1] for x in cells} & hcols)}

CACHE = os.path.join(os.path.expanduser("~"), ".claude", "skills", "_cache", "live-dumps")

def _stamp(path):
    s = os.stat(path)
    return [s.st_mtime_ns, s.st_size]

def _signature():
    with open(os.path.abspath(__file__), "rb") as f: return hashlib.sha1(f.read() + openpyxl.__version__.encode()).hexdigest()

def _stored(store, sig, stamp):
    try:
        with open(store, encoding="utf-8") as f: e = json.load(f)
        return e if e["signature"] == sig and e["stamp"] == stamp else None
    except (OSError, ValueError, KeyError, TypeError):
        return None

@contextlib.contextmanager
def _one_at_a_time(store, wait=90):
    """two passes start together and want the same master: the first reads it, the others wait for the result"""
    lock = store + ".lock"; t = time.time(); mine = False; denied = 0
    while True:
        try:
            os.close(os.open(lock, os.O_CREAT | os.O_EXCL)); mine = True; break
        except FileExistsError:
            try: left = time.time() - os.path.getmtime(lock) > 300       # its owner was killed
            except OSError: left = False
            if left:
                with contextlib.suppress(OSError): os.remove(lock)
            if time.time() - t > wait: break                              # read it ourselves
        except OSError:
            denied += 1                                                    # being deleted right now, or a folder we cannot write
            if denied > 10: break
        time.sleep(0.2)
    try: yield
    finally:
        if mine:
            with contextlib.suppress(OSError): os.remove(lock)

def read_book(path, wanted, cache=True):
    """-> {"sheets": [[title, state, max_row, max_column], ...] in book order, "cells": {title: scan_sheet()}}, where "cells" holds
    at least the sheets for which wanted(title, state) is true"""
    path = os.path.abspath(path)
    lacking = lambda e: e is None or any(wanted(t, st) and t not in e["cells"] for t, st, *_ in e["sheets"])
    def load(old):
        wb = fast_load(path)
        e = old or {"sheets": [[w.title, w.sheet_state, w.max_row, w.max_column] for w in wb.worksheets], "cells": {}}
        for w in wb.worksheets:
            if wanted(w.title, w.sheet_state) and w.title not in e["cells"]: e["cells"][w.title] = scan_sheet(w)
        return e
    if not cache: return load(None)
    store = os.path.join(CACHE, hashlib.sha1(os.path.normcase(path).encode()).hexdigest()[:16] + ".json")
    sig, stamp = _signature(), _stamp(path)
    e = _stored(store, sig, stamp)
    if not lacking(e):
        with contextlib.suppress(OSError): os.utime(store)
        return e
    with contextlib.suppress(OSError): os.makedirs(CACHE, exist_ok=True)
    with _one_at_a_time(store):
        e = _stored(store, sig, stamp)
        if not lacking(e): return e
        e = load(e)
        if _stamp(path) != stamp: return e                                 # saved while we read it: use once, keep nothing
        try:
            from book_cache import swap
            tmp = f"{store}.{os.getpid()}.tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                json.dump({"signature": sig, "stamp": stamp, "path": path, **{k: e[k] for k in ("sheets", "cells")}}, f, ensure_ascii=False)
            swap(tmp, store)
            for x in os.scandir(CACHE):                                    # not used for two weeks
                if time.time() - x.stat().st_mtime > 14 * 86400: os.remove(x.path)
        except (OSError, UnicodeError):
            with contextlib.suppress(OSError): os.remove(tmp)              # the cache is only a saving, never a reason to fail
    return e

def dump(workbook, out_dir, prefix=None, sheets=None, hidden=False, max_col=None, include_detail=False, cache=True):
    """write the dump files; -> the summary lines"""
    os.makedirs(out_dir, exist_ok=True)
    base = os.path.splitext(os.path.basename(workbook))[0]
    m = re.search(r"[PS][XS]J[A-Z][OB][0-9A-Z]{3}", base)   # 完了_阿部_PXJDO101_… -> PXJDO101
    name = prefix or (m.group(0) if m else base.split("_")[0])   # pass --prefix when two inputs share a first token
    picked = lambda t, st: (st == "visible" or hidden) and (not sheets or re.search(sheets, t))
    skipped = lambda t: t.startswith("詳細設計") and not include_detail
    book = read_book(workbook, lambda t, st: picked(t, st) and not skipped(t), cache)
    digest = []; summary = []; hid = []
    for n, state, nrow, ncol in book["sheets"]:
        if not picked(n, state): continue
        if skipped(n):
            summary.append(f"{n}\t{nrow}x{ncol}\tskipped"); continue
        hstate = "" if state == "visible" else f"\t{state}"
        if hstate: hid.append(f"{n}\tSHEET {state}")
        s = book["cells"][n]; hrows, hcols = set(s["hrows"]), set(s["hcols"])
        hr_used = set(); hc_used = set()
        lines = []; nd = npart = 0; row = None
        for r, c, live, kind, removed in s["cells"]:
            if max_col and c > max_col: continue
            if live is not None:
                if r != row: lines.append([]); row = r
                lines[-1].append(f"[{r},{c}]={live}")
                if r in hrows: hr_used.add(r)
                if c in hcols: hc_used.add(c)
            if kind:
                digest.append(f"{n} [{r},{c}] {kind}: {removed}")
                if kind == "PART": npart += 1
                else: nd += 1
        safe = "".join("_" if ch in '\\/:*?"<>|' else ch for ch in n)
        with open(os.path.join(out_dir, f"{name}_{safe}.txt"), "w", encoding="utf-8") as f: f.write("\n".join(" | ".join(x) for x in lines))
        if hr_used: hid.append(f"{n}\tROWS {_ranges(hr_used)}")
        if hc_used: hid.append(f"{n}\tCOLS {_ranges(hc_used)}")
        summary.append(f"{n}\t{nrow}x{max(ncol, max_col or 0)}\tdead={nd}\tpartial={npart}{hstate}")
    header = ("# _DELETED_DIGEST (openpyxl live dump): one line per removed or partially-struck cell.\n"
              "# An empty list below means nothing on the dumped sheets was struck or gray.\n")
    dname = f"_DELETED_DIGEST_{prefix}.txt" if prefix else "_DELETED_DIGEST.txt"
    with open(os.path.join(out_dir, dname), "w", encoding="utf-8") as f: f.write(header + "\n".join(digest))
    hname = f"_HIDDEN_{prefix}.txt" if prefix else "_HIDDEN.txt"
    hhead = ("# _HIDDEN: hidden sheets (SHEET hidden|veryHidden) and, per dumped sheet, the hidden rows/columns\n"
             "# that hold live text (ROWS / COLS, ranges). A finding on any of them is prefixed 【非表示】.\n")
    with open(os.path.join(out_dir, hname), "w", encoding="utf-8") as f: f.write(hhead + "\n".join(hid))
    return summary

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("workbook"); ap.add_argument("out_dir", nargs="?")
    ap.add_argument("--prefix"); ap.add_argument("--sheets"); ap.add_argument("--hidden", action="store_true")
    ap.add_argument("--max-col", type=int)
    ap.add_argument("--include-detail", action="store_true", help="also dump 詳細設計* sheets")
    ap.add_argument("--no-cache", action="store_true", help="read the workbook itself and store nothing")
    ap.add_argument("--warm", action="store_true", help="only store the visible sheets for later dumps; no out_dir, no output files")
    a = ap.parse_args()
    if a.warm:
        read_book(a.workbook, lambda t, st: st == "visible" and not t.startswith("詳細設計")); return
    if not a.out_dir: ap.error("out_dir is required")
    summary = dump(a.workbook, a.out_dir, a.prefix, a.sheets, a.hidden, a.max_col, a.include_detail, not a.no_cache)
    if not summary: print(f"WARNING: no sheet matched (--sheets {a.sheets!r}); only the digest was written", file=sys.stderr)
    print("\n".join(summary))

if __name__ == "__main__":
    main()
