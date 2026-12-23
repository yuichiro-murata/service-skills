r"""How often a wording occurs in the WG's design docs ("is it house usage?"), without opening 120 workbooks every time.

build:  python corpus_text.py <...\01_Doc\08_機能定義書\<WG>> <out.tsv.gz> [--check]
        One line per live cell with text of every book build_param_index.py covers (PHASE1-3 top level) and of XXXXX000_ｾﾙﾌﾁｪｯｸ用:
        book, sheet, sheet state, [row,col], text (line feed = ⏎). 詳細設計* and pure numbers are left out. Struck and gray text is
        dropped as in live_dump.py. Only books that changed are read again. --check prints FRESH or STALE.
search: python corpus_text.py --grep <out.tsv.gz> [--exclude <program ID>] [--examples N] <text or re:REGEX> ...
        Per wording: occurrences, cells and workbooks in the PHASE books (--exclude drops the program under review), the same
        for the self-check workbook on its own, and examples. Every sheet counts, hidden ones too (marked).
"""
import argparse, glob, gzip, os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from book_cache import cached_map
from build_param_index import books
from xlsx_zip import iter_sheets

SELF = "XXXXX000"


def scan(p):
    try:
        return [[n, st, r, c, v] for n, st, rows in iter_sheets(p, include_hidden=True) if not n.startswith("詳細設計")
                for r in sorted(rows) for c, v in sorted(rows[r].items()) if not re.fullmatch(r"[\s\d.,+-]*", v)]
    except Exception as e:
        return f"{type(e).__name__}: {e}"


def paths(wg): return books(wg) + sorted(p for p in glob.glob(os.path.join(wg, SELF + "*.xls[xm]")))


def head(ps): return "# " + " ".join(f"{os.path.basename(p)}|{os.stat(p).st_mtime_ns}|{os.path.getsize(p)}" for p in ps) + "\n"


def grep(tsv, words, exclude, examples):
    rx = [(w, re.compile(w[3:] if w.startswith("re:") else re.escape(w))) for w in words]
    hit = {w: [] for w in words}
    plain = not any(w.startswith("re:") or "\n" in w for w in words)
    with gzip.open(tsv, "rt", encoding="utf-8", newline="\n") as f:
        next(f)
        for line in f:
            if plain and not any(w in line for w in words): continue
            b, sh, st, at, v = line.rstrip("\n").split("\t", 4)
            if exclude and exclude in b: continue
            v = v.replace("⏎", "\n")
            for w, r in rx:
                m = list(r.finditer(v))
                if m: hit[w].append((b, sh, st, at, v, m[0].start(), len(m)))
    for w in words:
        own = [h for h in hit[w] if h[0].startswith(SELF)]; h = [x for x in hit[w] if not x[0].startswith(SELF)]
        n = lambda x: f"{sum(y[6] for y in x)}件/{len(x)}ｾﾙ"
        print(f"=== {w}: {n(h)}/{len({x[0] for x in h})}冊  ｾﾙﾌﾁｪｯｸ用 {n(own)}")
        seen = set()
        for b, sh, st, at, v, s, _ in h + own:
            if b in seen: continue
            if len(seen) == examples: break
            seen.add(b); print(f"  {b} | {sh}{'' if st == 'visible' else '【非表示】'} {at} | {v[max(0, s - 30):s + 50]!r}")


def main():
    ap = argparse.ArgumentParser(); ap.add_argument("args", nargs="+"); ap.add_argument("--check", action="store_true")
    ap.add_argument("--grep", action="store_true"); ap.add_argument("--exclude"); ap.add_argument("--examples", type=int, default=5)
    a = ap.parse_intermixed_args(); sys.stdout.reconfigure(encoding="utf-8")
    if a.grep: return grep(a.args[0], a.args[1:], a.exclude, a.examples)
    wg, out = a.args; ps = paths(wg); h = head(ps)
    if a.check:
        try:
            with gzip.open(out, "rt", encoding="utf-8", newline="\n") as f: print("FRESH" if f.readline() == h else "STALE")
        except (OSError, EOFError): print("STALE")
        return
    res = cached_map(scan, ps, "corpus", failed=lambda r: isinstance(r, str))
    with gzip.open(out, "wt", encoding="utf-8", newline="\n", compresslevel=1) as f:
        f.write(h)
        for p, r in zip(ps, res):
            if isinstance(r, str): print(f"ERROR\t{os.path.basename(p)}\t{r}"); continue
            for n, st, y, x, v in r:
                v = v.replace("\r", "").replace("\n", "⏎").replace("\t", " ")
                f.write(f"{os.path.basename(p)}\t{n}\t{st}\t[{y},{x}]\t{v}\n")
    print(f"books={len(ps)} cells={sum(len(r) for r in res if not isinstance(r, str))}")


if __name__ == "__main__":
    main()
