"""Read a shared-dump .txt correctly: tokens grouped by the [row,col] inside them, never by physical line.

A cell value can contain a newline, so one sheet row can span several physical lines of the dump;
reading line by line silently drops every token after the first embedded newline (this produced a
false "missing join condition" finding on PSJCO501 TSJCA311 row 70). Values are returned verbatim -
never trim them; leading/trailing spaces are significant in these workbooks.

    import sys; sys.path.insert(0, r"<plugin>/skills/_shared/scripts")
    from dump_cells import load, rows
    cells = load(path)          # {(row, col): value}
    R = rows(cells)             # {row: {col: value}}

CLI:  python dump_cells.py <dump.txt> [row [row2]]   -> prints those rows as "row: col='value' | ..." (repr)
      python dump_cells.py <dump.txt> 95-260 560-800 1744 …   -> several row blocks in one call, each under "== 95-260"
      python dump_cells.py --read <dump_dir> <read_dir>  -> a copy of every sheet for READING: "[row] col=value | col=value", the row
      number once per row instead of once per cell (PSJCO405 画面設計書(GSJC405A), 2026-12-23: 141,700 -> 108,700 tokens). Values, their
      line breaks and their order are the same. Prints "<file> <KB> <line ranges for the Read tool>".
"""
import collections, glob, os, re, sys

_TOK = re.compile(r"\[(\d+),(\d+)\]=")

def load(path):
    text = open(path, encoding="utf-8-sig").read().replace("\r\n", "\n")
    ms = list(_TOK.finditer(text)); cells = {}
    if not ms and re.match(r"\[\d+\] \d+=", text): raise ValueError(f"{path}: the reading copy has no [row,col]= marks; load the same file of dump\\")
    for i, m in enumerate(ms):
        end = ms[i + 1].start() if i + 1 < len(ms) else len(text)
        v = text[m.end():end]
        if v.endswith(" | "): v = v[:-3]          # separator before the next token on the same line
        elif v.endswith("\n"): v = v[:-1]         # end of the physical line that closes this row
        cells[(int(m.group(1)), int(m.group(2)))] = v
    return cells

def rows(cells):
    r = collections.defaultdict(dict)
    for (a, b), v in cells.items(): r[a][b] = v
    return dict(r)

def reading(cells):
    out = []; row = None
    for (r, c), v in cells.items():
        out.append(f"{'' if row is None else chr(10)}[{r}] {c}={v}" if r != row else f" | {c}={v}"); row = r
    return "".join(out)

def ranges(text, budget=23000):
    """line ranges that each fit one Read call (its limit is 25,000 tokens; the weights were within 5 % on 4 measured reads)"""
    out = []; lo = 1; used = 0; lines = text.split("\n")
    for n, x in enumerate(lines, 1):
        a = sum(ch < "\x80" for ch in x); t = 4 + 1.7 * x.count(" | ") + 0.34 * a + 2.1 * (len(x) - a)
        if used + t > budget and n > lo: out.append((lo, n - 1)); lo, used = n, 0
        used += t
    return out + [(lo, len(lines))]

def show(rg): return "全部" if len(rg) == 1 else ", ".join(f"{a}-{b}" for a, b in rg)

if __name__ == "__main__":
    if len(sys.argv) == 4 and sys.argv[1] == "--read":
        sys.stdout.reconfigure(encoding="utf-8"); os.makedirs(sys.argv[3], exist_ok=True)
        for p in sorted(glob.glob(os.path.join(glob.escape(sys.argv[2]), "*.txt")), key=os.path.basename):
            if os.path.basename(p).startswith("_"): continue
            t = reading(load(p)); q = os.path.join(sys.argv[3], os.path.basename(p))
            with open(q, "w", encoding="utf-8") as f: f.write(t)
            print(f"{os.path.basename(p)}\t{len(t.encode()) // 1024 + 1}KB\t{show(ranges(t))}")
        sys.exit()
    if len(sys.argv) < 2: sys.exit(__doc__)
    R = rows(load(sys.argv[1]))
    if not R: sys.exit(f"{sys.argv[1]}: no cells (empty sheet or not a dump file)")
    if len(sys.argv) > 4 or any("-" in x for x in sys.argv[2:]):
        if any(not re.fullmatch(r"\d+(-\d+)?", x) for x in sys.argv[2:]): sys.exit("row blocks are written 95-260 or 1744")
        for x in sys.argv[2:]:
            lo, hi = (int(y) for y in (x.split("-") * 2)[:2]); print(f"== {x}")
            for a in sorted(R):
                if lo <= a <= hi: print(f"{a}: " + " | ".join(f"{b}={R[a][b]!r}" for b in sorted(R[a])))
        sys.exit()
    if any(not x.isdigit() for x in sys.argv[2:4]): sys.exit("row arguments must be numbers")
    lo = int(sys.argv[2]) if len(sys.argv) > 2 else min(R)
    hi = int(sys.argv[3]) if len(sys.argv) > 3 else (lo if len(sys.argv) > 2 else max(R))
    if hi < lo: lo, hi = hi, lo
    for a in sorted(R):
        if lo <= a <= hi:
            print(f"{a}: " + " | ".join(f"{b}={R[a][b]!r}" for b in sorted(R[a])))
