r"""Every ﾃｰﾌﾞﾙﾚｲｱｳﾄ file that can belong to a table ID of the design doc, dumped live, so no check has to locate and dump them.

IDs: every T/V table ID in the live dump (a developer's schema prefix, HAYA_TSJCD403, is ignored). Files: the top-level
<WG番号>_<WG名>WG\07_データベース・ファイル設計書(仮) folders, recursive, and the flat 01_Doc\07_データベース・ファイル設計書 at its own
level only (its subfolders are superseded snapshots). A file belongs to an ID when A6 of its sheet named exactly ﾃｰﾌﾞﾙﾚｲｱｳﾄ is that
ID; the file name only narrows the search (TXJCM007_B_… is another table).
It LISTS, it does not decide: xlsx-db-column-check step 3 says which file counts (PH3 > PH2 > top-level, two files with one A6,
tables of another WG against the flat copy).

  <out>\INDEX.tsv      id, order (1 = first by PH3 > PH2 > top-level > flat), place, F6 (table name), dump file, workbook
                       「なし」 = no file has this A6 (a file whose name fits but whose A6 differs is named there)
  <out>\<ID>\          <ID>_ﾃｰﾌﾞﾙﾚｲｱｳﾄ.txt (+ SQL for a view), _DELETED_DIGEST_<ID>.txt, _HIDDEN_<ID>.txt: the order-1 file, as
                       `live_dump.py <file> <out>\<ID> --sheets "^ﾃｰﾌﾞﾙﾚｲｱｳﾄ$" --prefix <ID>` writes it
  <out>\<ID>@<place>\  the other files of that ID

usage: python layout_dump.py <dump_dir> <out_dir> <project root (holds 01_Doc)>
"""
import collections, glob, multiprocessing as mp, os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from dump_cells import load
from live_dump import dump, read_book

ID = re.compile(r"(?<![0-9A-Za-z])[TV][XS]J[A-Z]{2}[0-9]{3}(?:_?[0-9A-Z]+)*(?![0-9A-Za-z])")
SHEET = "ﾃｰﾌﾞﾙﾚｲｱｳﾄ"


def base(i): return re.match(r"[TV][XS]J[A-Z]{2}\d{3}", i).group(0)


def head(path):
    """(A6, F6) of the layout sheet, or (None, reason)"""
    try:
        c = read_book(path, lambda t, st: t == SHEET and st == "visible")["cells"].get(SHEET)
    except Exception as e:
        return None, f"{type(e).__name__}: {e}"
    if c is None: return None, f"ｼｰﾄ {SHEET} なし"
    v = {(x[0], x[1]): x[2] for x in c["cells"] if x[0] == 6 and x[2] is not None}
    return (v.get((6, 1)) or "").strip(), (v.get((6, 6)) or "").strip().replace("\n", " ")


def write(job):
    path, out, tid = job
    dump(path, out, prefix=tid, sheets=f"^({SHEET}|SQL)$" if tid[0] == "V" else f"^{SHEET}$")


def main():
    if len(sys.argv) != 4: sys.exit(__doc__)
    dumps, out, root = sys.argv[1:4]
    sys.stdout.reconfigure(encoding="utf-8")
    ids = set()
    for f in glob.glob(os.path.join(glob.escape(dumps), "*.txt")):
        if os.path.basename(f).startswith("_"): continue
        ids.update(ID.findall(os.path.basename(f)))
        for v in load(f).values(): ids.update(ID.findall(v))
    files = []                                            # (order, place, path)
    for top in sorted(glob.glob(os.path.join(root, "*WG", "07_データベース・ファイル設計書(仮)"))):
        for d, _sub, names in os.walk(top):
            rel = os.path.relpath(d, top); parts = rel.split(os.sep)
            order, place = (0, "PH3") if "PH3" in parts else (1, "PH2") if "PH2" in parts else (2, "top") if rel == "." else (3, "_".join(parts))
            files += [(order, place, os.path.join(d, n)) for n in names]
    flat = os.path.join(root, "01_Doc", "07_データベース・ファイル設計書")
    files += [(4, "flat", p) for p in glob.glob(os.path.join(flat, "*.xls*"))]
    want = {base(i) for i in ids}
    files = sorted(x for x in files if re.search(r"\.xls[xm]$", x[2], re.I) and re.match(r"[TV][XS]J[A-Z]{2}\d{3}", os.path.basename(x[2]))
                   and base(os.path.basename(x[2])) in want)
    os.makedirs(out, exist_ok=True)
    with mp.Pool(min(6, max(1, len(files)))) as pool:
        heads = pool.map(head, [p for _o, _pl, p in files], chunksize=1)
        by = collections.defaultdict(list); other = collections.defaultdict(list)
        for (_o, place, p), (a6, f6) in zip(files, heads):
            if a6 in ids: by[a6].append((place, f6, p))
            else: other[base(os.path.basename(p))].append(f"{place}: {os.path.basename(p)} ({'A6=' + a6 if a6 else f6 if a6 is None else 'A6 空'})")
        rows, jobs = [], []
        for i in sorted(ids):
            seen = collections.Counter()
            for n, (place, f6, p) in enumerate(by[i], 1):
                seen[place] += 1
                d = os.path.join(out, i if n == 1 else f"{i}@{place}" + (f"_{seen[place]}" if seen[place] > 1 else ""))
                jobs.append((p, d, i)); rows.append((i, str(n), place, f6, os.path.join(d, f"{i}_{SHEET}.txt"), p))
            if not by[i]: rows.append((i, "なし", "", "", "", " / ".join(other[base(i)]) or "-"))
        pool.map(write, jobs, chunksize=1)
    with open(os.path.join(out, "INDEX.tsv"), "w", encoding="utf-8") as f:
        f.write("# id<TAB>order<TAB>place<TAB>F6<TAB>dump<TAB>workbook   (candidates by A6; xlsx-db-column-check step 3 decides)\n")
        f.writelines("\t".join(r) + "\n" for r in rows)
    print(f"ids={len(ids)} files={len(jobs)} none={sum(r[1] == 'なし' for r in rows)}")


if __name__ == "__main__":
    main()
