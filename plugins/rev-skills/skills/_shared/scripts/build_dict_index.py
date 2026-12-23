"""Screen-item dictionary index (82.画面項目辞書_<WG>.xlsx -> id,name CSV) and the per-program subset.

The rules are reference-index.md's: dictionary sheets are found by their header pair (画面項目ID / 画面項目名, with 連番 under
the ID group), never by name; visible sheets only; the ID is ＩＤ + 連番 joined; a row without 連番 is a separator; a struck
or gray 連番 (or ＩＤ) = a retired entry, dropped; a partly struck cell keeps its live text (renamed in place). The CSV is
sectioned (`# sheet:` lines) and quoted when a value has a comma, quote, line break or surrounding space.

usage: python build_dict_index.py <82.画面項目辞書_X.xlsx> <out.csv> [--check]    (--check: print FRESH/STALE, exit 0/1)
       python build_dict_index.py --subset <index.csv> <dump_dir> <subset.csv>  (records whose ID occurs in the live dump)
"""
import datetime, glob, os, re, sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
RUN = re.compile(r"[0-9A-Za-z_０-９Ａ-Ｚａ-ｚ]{4,}")   # ASCII and full-width: SJCGSJC30８A is one ID


def q(s):
    s = s or ""
    return '"' + s.replace('"', '""') + '"' if re.search(r'[",\r\n]', s) or s != s.strip() else s


def fresh(src, out):
    if not os.path.exists(out): return False
    with open(out, encoding="utf-8-sig") as f: head = [f.readline() for _ in range(8)]
    m = next((h.split(": ", 1)[1].strip() for h in head if h.startswith("# source-mtime-utc: ")), None)
    n = next((h.split(": ", 1)[1].strip() for h in head if h.startswith("# source-length: ")), None)
    if not m or not n: return False
    m = re.sub(r"(\.\d{6})\d+", r"\1", m.replace("Z", "+00:00"))   # PowerShell writes 7 fractional digits
    st = os.stat(src)
    return abs(datetime.datetime.fromisoformat(m).timestamp() - st.st_mtime) < 1 and int(n) == st.st_size


def build(src, out):
    from live_dump import classify, fast_load
    st = os.stat(src)
    mt = datetime.datetime.fromtimestamp(st.st_mtime, datetime.timezone.utc).isoformat().replace("+00:00", "Z")
    L = ["# index: screen-item-dictionary", f"# source: {os.path.basename(src)}", f"# source-mtime-utc: {mt}",
         f"# source-length: {st.st_size}", "# columns: id,name"]
    sheets = recs = retired = 0

    def live(c):
        t, kind, _ = classify(c)
        return t.strip("\r\n") if kind == "PART" else t      # struck old value leaves its line break behind

    for ws in fast_load(src).worksheets:
        if ws.sheet_state != "visible": continue
        hr = gc = nc = 0
        for row in ws.iter_rows(max_row=20, max_col=60):
            lab = {str(c.value).strip(): c.column for c in row if c.value is not None}
            if "画面項目ID" in lab and "画面項目名" in lab:
                hr, gc, nc = row[0].row, lab["画面項目ID"], lab["画面項目名"]; break
        if not hr: continue
        sub = str(ws.cell(hr + 1, gc + 1).value or "").strip()
        if sub != "連番": sys.exit(f"unexpected dictionary layout in {ws.title}: expected 連番, got {sub!r}")
        sheets += 1; L.append(f"# sheet: {ws.title}")
        for r in range(hr + 2, ws.max_row + 1):
            pre, seq = ws.cell(r, gc), ws.cell(r, gc + 1)
            if seq.value is None or not (str(pre.value or "") + str(seq.value)).strip(): continue
            a, b = live(pre), live(seq)
            i = ((a or "") + (b or "")).strip()
            if b is None or not i or (a is None and str(pre.value or "").strip()): retired += 1; continue
            L.append(q(i) + "," + q(live(ws.cell(r, nc)))); recs += 1
    if not sheets: sys.exit(f"no dictionary sheet found in {src}")
    with open(out, "w", encoding="utf-8", newline="") as f: f.write("\n".join(L) + "\n")
    print(f"sheets={sheets} records={recs} retired={retired}")


def records(text):
    """'#' lines and whole records: a quoted value may hold line breaks"""
    buf = ""
    for line in text.split("\n"):
        buf = buf + "\n" + line if buf else line
        if not buf.startswith("#") and buf.count('"') % 2: continue
        if buf: yield buf
        buf = ""


def subset(index, dump, out):
    toks = set()
    files = [f for f in glob.glob(os.path.join(glob.escape(dump), "*.txt")) if not os.path.basename(f).startswith("_")]
    if not files: sys.exit(f"no sheet dumps under {dump}")
    for f in files: toks.update(t.lower() for t in RUN.findall(open(f, encoding="utf-8-sig").read()))
    keep = []; total = n = 0
    for rec in records(open(index, encoding="utf-8-sig", newline="").read().replace("\r\n", "\n")):
        if rec.startswith("#"): keep.append(rec); continue
        total += 1
        i = re.match(r'"((?:[^"]|"")*)"', rec)
        i = i.group(1).replace('""', '"') if i else rec.split(",", 1)[0]
        if i.lower() in toks: keep.append(rec); n += 1
    keep.append(f"# full-index-record-count: {total}")
    with open(out, "w", encoding="utf-8", newline="") as f: f.write("\n".join(keep) + "\n")
    print(f"subset={n} of {total}")


if __name__ == "__main__":
    a = [x for x in sys.argv[1:] if not x.startswith("--")]
    if "--subset" in sys.argv and len(a) == 3: subset(*a)
    elif len(a) != 2: sys.exit(__doc__)
    elif "--check" in sys.argv:
        ok = fresh(*a); print("FRESH" if ok else "STALE"); sys.exit(0 if ok else 1)
    else: build(*a)
