r"""Everything a REV needs before its check agents start, in one command: rev-program-review Step 3.1-3.2.

  dump\      live dump of the workbook, hidden sheets included (live_dump.py), _DELETED_DIGEST.txt, _HIDDEN.txt
  read\      the same sheets for the Read tool: "[row] col=value | col=value" (dump_cells.py), a fifth to a quarter smaller
  scans\     the scripts whose output does not depend on who runs them, run ONCE for both passes:
             marking.txt (W12-W14), accordion.tsv (W18), kind.txt (W1f), fills.tsv (check 14d), format.pkl (font/merge scan)
  outline.txt  the section headings of every sheet with their rows: where to look, without reading the sheet
  layouts\   every ﾃｰﾌﾞﾙﾚｲｱｳﾄ candidate of the table IDs in the workbook, dumped, INDEX.tsv (layout_dump.py)
  img\       the pictures: index.tsv, covered.txt, PNGs (checks 5, 13, W17)
  subset_*   the program's part of each 画面項目辞書 index
  MANIFEST.md  every path, the per-sheet dead=/partial= counts, the line ranges to read each sheet and SKILL.md in, and which
             conditional sections apply; also printed

The masters the checks read (WARM below) are read once into live_dump.py's store, so every agent's own live_dump call on them
takes about a second. The shared indexes/lookups go to ~/.claude/skills/_cache/reference-index and are rebuilt only when stale (each builder's own
--check), written to a temporary name and swapped in, so a parallel session never reads half a file.
Never writes the workbook. A step that fails is listed under 失敗 and the exit code is 1: run that step by hand.

usage: python rev_prep.py <workbook.xlsx> <out_dir> [--checks all|LIST] [--wg-dir DIR]
  LIST   comma-separated skill names, or internal,io,column,naming,update,report,format,typo,file,writing
  --wg-dir  the program's 01_Doc\08_機能定義書\<WG> folder, when the workbook is a copy outside it
"""
import argparse, concurrent.futures as cf, glob, json, os, re, subprocess, sys, threading, time, unicodedata
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from book_cache import swap
from dump_cells import load, ranges, reading, show
SHORT = {"internal": "design-doc-internal-consistency", "io": "design-doc-io-table-check", "column": "xlsx-db-column-check",
         "naming": "naming-standard-compliance", "update": "update-condition-completeness", "report": "report-design-check",
         "format": "design-doc-formatting-consistency", "typo": "design-doc-typo-check", "file": "file-output-spec-check",
         "writing": "design-doc-writing-rules"}
# <common>\ = 01_Doc\04_共通設計, <list>\ = 01_Doc\06_システム設計書（一覧、管理台帳）; {wg} = 工程管理 etc. -> the checks that read it
WARM = {"common/04.ﾒｯｾｰｼﾞ管理_共通.xlsx": "internal typo", "common/04.ﾒｯｾｰｼﾞ管理_{wg}.xlsx": "internal typo",
        "common/05.ｼｽﾃﾑ共通設計書.xlsx": "io naming file", "common/06.自動採番管理.xlsx": "io", "common/07.共通項目取得.xlsx": "io column report",
        "common/02.共通ｺｰﾄﾞﾏｽﾀ設定値_{wg}.xlsx": "column", "wg/XJC_ｼｽﾃﾑ共通設計書.xlsx": "internal", "list/06-01_機能一覧_{wg}*.xlsx": "naming",
        "list/06-06_DB一覧_*.xlsx": "io", "list/06-03_帳票一覧_{wg}.xlsm": "report", "list/06-04_ﾌｧｲﾙ一覧_{wg}.xlsm": "file"}
DICT = {"Z": "共通", "A": "基準情報", "B": "受注出荷", "C": "工程管理", "D": "品質管理"}
HEAD = re.compile(r"[ⅠⅡⅢⅣⅤⅥⅦⅧⅨⅩ]．|\(\d+\)|[0-9０-９]{1,2}．|更新条件|更新区分|処理区分")
ENV = dict(os.environ, PYTHONIOENCODING="utf-8")
heavy = threading.Semaphore(2)     # the folder-wide builders use up to 8 processes each: two at a time
lock = threading.Lock()
times, failed, paths = {}, [], {}


def run(label, script, *args):
    t = time.time()
    p = subprocess.run([sys.executable, os.path.join(HERE, script), *map(str, args)], env=ENV, capture_output=True,
                       text=True, encoding="utf-8", errors="replace")
    with lock: times[label] = times.get(label, 0) + time.time() - t
    return p


def step(label, script, *args, out=None):
    p = run(label, script, *args)
    if p.returncode:
        with lock: failed.append(f"{label}: {script} rc={p.returncode} {(p.stderr or p.stdout).strip()[-300:]}")
        return None
    if out:
        with open(out, "w", encoding="utf-8") as f: f.write(p.stdout)
    return p.stdout


def swap_in(label, script, args, out):
    """build into a temporary name, then replace; the builder's messages are kept beside it (.log)"""
    tmp = f"{out}.{os.getpid()}.tmp"
    try:
        s = step(label, script, *args, tmp)
        if s is None: return False
        swap(tmp, out)
        with open(out + ".log", "w", encoding="utf-8") as f: f.write(s)
        return True
    finally:
        if os.path.exists(tmp): os.remove(tmp)


def cached(label, script, src, out, check=True):
    if not os.path.exists(src):
        with lock: failed.append(f"{label}: not found {src}")
        return
    state = "FRESH"
    if not (check and os.path.exists(out) and "FRESH" in run(label, script, src, out, "--check").stdout):
        with heavy:
            if not swap_in(label, script, [src], out): return
        state = "rebuilt"
    with lock: paths[label] = (out, state)


def kbn(src, out):
    import datetime
    try:
        j = json.load(open(out, encoding="utf-8")); st = os.stat(src)
        m = datetime.datetime.fromisoformat(j["source-mtime-utc"]).timestamp()
        ok = abs(m - st.st_mtime) < 1 and int(j["source-length"]) == st.st_size
    except Exception:
        ok = False
    if ok or swap_in("区分名称 index", "build_kbn_index.py", [src], out):
        with lock: paths["区分名称 index"] = (out, "FRESH" if ok else "rebuilt")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("workbook"); ap.add_argument("out_dir"); ap.add_argument("--checks", default="all"); ap.add_argument("--wg-dir")
    a = ap.parse_args()
    if hasattr(sys.stdout, "reconfigure"): sys.stdout.reconfigure(encoding="utf-8")
    wb = os.path.abspath(a.workbook); out = os.path.abspath(a.out_dir)
    names = list(SHORT) if a.checks == "all" else [x.strip() for x in a.checks.split(",") if x.strip()]
    back = {v: k for k, v in SHORT.items()}
    on = {back.get(n.split(":")[-1], n) for n in names}
    if on - set(SHORT): sys.exit(f"unknown check: {sorted(on - set(SHORT))}")
    m = re.match(r"(.*?[\\/]01_Doc[\\/]08_機能定義書[\\/][^\\/]+)(?:[\\/]|$)", os.path.abspath(a.wg_dir) + os.sep if a.wg_dir else wb)
    if not m: sys.exit("the workbook is not under 01_Doc\\08_機能定義書\\<WG>: pass --wg-dir")
    wg = m.group(1); spec = os.path.dirname(wg); common = os.path.join(os.path.dirname(spec), "04_共通設計")
    m = re.search(r"[PS][XS]J[A-Z][OB][0-9A-Z]{3}", os.path.basename(wb)); pid = m.group(0) if m else ""
    dump, scans, img = (os.path.join(out, d) for d in ("dump", "scans", "img"))
    if os.path.isdir(dump) and os.listdir(dump): sys.exit(f"{dump} is not empty: use a new out_dir (old sheets would mix in)")
    for d in (dump, scans, img): os.makedirs(d, exist_ok=True)
    cache = os.path.join(os.path.expanduser("~"), ".claude", "skills", "_cache", "reference-index"); os.makedirs(cache, exist_ok=True)
    C = lambda n: os.path.join(cache, n)
    wgn = os.path.basename(wg); t0 = time.time(); summary = []; dicts = []; layout = []; pre = []; heads = []; lay, read = os.path.join(out, "layouts"), os.path.join(out, "read")
    ex = cf.ThreadPoolExecutor(4)

    def dump_and_after():
        s = step("dump", "live_dump.py", wb, dump, "--hidden")
        if s is None: return
        os.makedirs(read, exist_ok=True)
        for x in s.strip().split("\n"):
            safe = "".join("_" if ch in '\\/:*?"<>|' else ch for ch in x.split("\t")[0])
            f = [p for p in glob.glob(os.path.join(glob.escape(dump), "*.txt")) if os.path.basename(p).endswith(f"_{safe}.txt")]
            f = min(f, key=len) if f else None      # <prefix>_<sheet>: the shortest name is the sheet itself (NEW_… sheets end alike)
            if f:
                c = load(f); pre.append(os.path.basename(f)[:-len(f"_{safe}.txt")]); t = reading(c)
                heads.append(f"## {x.split(chr(9))[0]}")
                heads.extend(f"[{r}] {v.strip().split(chr(10))[0][:70]}" for (r, k), v in c.items() if k <= 5 and HEAD.match(v.strip()))
                with open(os.path.join(read, os.path.basename(f)), "w", encoding="utf-8") as g: g.write(t)
                x += f"\t{len(t.encode()) // 1024 + 1}KB\t読む行 {show(ranges(t))}"
            summary.append(x)
        with open(os.path.join(out, "outline.txt"), "w", encoding="utf-8") as g: g.write("\n".join(heads) + "\n")
        jobs = []; used = set()
        if on & {"internal", "writing"}:
            jobs.append(ex2.submit(step, "図", "extract_images.py", wb, img, "--dump", dump, "--hidden"))
        if on & {"internal", "writing", "report", "file"}:
            for f in glob.glob(os.path.join(glob.escape(dump), "*.txt")):
                if not os.path.basename(f).startswith("_"):
                    for t in re.findall(r"[0-9A-Za-z_]{4,}", open(f, encoding="utf-8").read()):
                        x = re.match(r"(?:MENU)?[XS]J([ABCDZ])", t)
                        if x: used.add(x.group(1))
            if "writing" in on: used.add("Z")
            for k in sorted(used): jobs.append(ex2.submit(one_dict, DICT[k]))
        if on & {"io", "column", "update"}:
            s = step("ﾚｲｱｳﾄ", "layout_dump.py", dump, lay, os.path.dirname(os.path.dirname(spec)))
            if s: layout.append(s.strip())
        for j in jobs: j.result()

    def one_dict(n):
        src = os.path.join(common, f"82.画面項目辞書_{n}.xlsx"); idx = C(f"idx_screen-item-dictionary_82.画面項目辞書_{n}.csv")
        cached(f"画面項目辞書 {n}", "build_dict_index.py", src, idx)
        if f"画面項目辞書 {n}" in paths:
            sub = os.path.join(out, "subset_" + os.path.basename(idx))
            s = step("辞書 subset", "build_dict_index.py", "--subset", idx, dump, sub)
            if s: dicts.append((n, sub, idx, s.strip()))

    ex2, ex3 = cf.ThreadPoolExecutor(3), cf.ThreadPoolExecutor(3)
    J = [ex.submit(dump_and_after)]
    place = {"common": common, "wg": wg, "list": os.path.join(os.path.dirname(spec), "06_システム設計書（一覧、管理台帳）")}
    for k, who in WARM.items():
        d, n = k.split("/")
        if on & set(who.split()):
            J += [ex3.submit(run, "台帳", "live_dump.py", p, "--warm")     # a failure shows when an agent dumps it
                  for p in glob.glob(os.path.join(glob.escape(place[d]), n.format(wg=wgn.split("_", 1)[-1]))) if "~$" not in p]
    if "format" in on: J.append(ex.submit(step, "書式", "format_extract.py", wb, os.path.join(scans, "format.pkl"), out=os.path.join(scans, "format.txt")))
    if "typo" in on: J.append(ex.submit(cached, "corpus text", "corpus_text.py", wg, C(f"lookup_corpus_{wgn}.tsv.gz")))
    if "internal" in on:
        J += [ex.submit(kbn, os.path.join(common, "09.区分名称_step2.xlsx"), C("idx_kbn-name_09.区分名称_step2.json")),
              ex.submit(cached, "parameter index", "build_param_index.py", wg, C(f"idx_param_{wgn}.json")),
              ex.submit(step, "画面ｲﾒｰｼﾞの塗り", "sheet_fills.py", wb, "画面ｲﾒｰｼﾞ", os.path.join(scans, "fills.tsv"))]
        if os.path.exists(os.path.join(wg, "XJC_ｼｽﾃﾑ共通設計書.xlsx")):
            J.append(ex.submit(cached, "relation index", "build_relation_index.py", wg, C(f"idx_relation_{wgn}.json")))
    if on & {"internal", "writing"}:
        J.append(ex.submit(cached, "program-name list", "build_program_list.py", spec, C("lookup_program-name_08_機能定義書_ALL.tsv"), False))
    if "writing" in on:
        kind = C(f"lookup_kind_{wgn}.tsv")

        def kinds():
            cached("入力可文字種 table", "build_kind_table.py", wg, kind)
            if "入力可文字種 table" in paths and pid:
                step("W1f", "kind_consistency.py", kind, pid, out=os.path.join(scans, "kind.txt"))   # only the two # lines = no candidate
        J += [ex.submit(step, "W12-W14", "marking_scan.py", wb, os.path.join(scans, "marking.txt"), "--hidden"),
              ex.submit(step, "W18", "accordion_tab_scan.py", wb, out=os.path.join(scans, "accordion.tsv")),
              ex.submit(cached, "zoom list", "build_zoom_list.py", common, C("lookup_zoom_03.ｽﾞｰﾑ管理台帳.tsv")),
              ex.submit(cached, "screen-name list", "build_screen_list.py", spec, C("lookup_screen-name_08_機能定義書_ALL.tsv")),
              ex.submit(kinds)]
    for j in J:
        try: j.result()
        except Exception as e: failed.append(f"{type(e).__name__}: {e}")

    # which conditional sections apply — each test errs towards "applies"
    flags = []
    if "internal" in on:
        rel = None
        if "relation index" in paths:
            p = json.load(open(paths["relation index"][0], encoding="utf-8"))["programs"].get(pid)
            if p is not None:
                c = [x for x in p.get("calls", []) if x.get("kind") != "D"]; d = p.get("data", [])
                rel = bool(c or d); note = f"呼び出し {len(c)}・データ {len(d)}（非表示ｼｰﾄ分を含む）"
        if rel is None: rel, note = True, "relation index で判定できず — 自分で確認する"
        flags.append(f"- internal check 19 (common-process.md): {'該当 — ' + note if rel else '該当なし — 読まない'}")
    if "column" in on:
        hit = []
        for f in glob.glob(os.path.join(glob.escape(dump), "*.txt")):
            b = os.path.basename(f)
            if b.startswith("_") or not re.search(r"機能定義書|画面設計書", b): continue
            for x in re.finditer(r"\[(\d+),(\d+)\]=((?:(?!\[\d+,\d+\]=).)*)", open(f, encoding="utf-8").read(), re.S):
                if 53 <= int(x.group(2)) <= 104 and re.search(r"\b(SELECT|WITH|FROM)\b", unicodedata.normalize("NFKC", x.group(3)), re.I | re.A):
                    hit.append((b[:-4], int(x.group(1)), int(x.group(2))))
        g = []                                     # every candidate, close rows of one sheet as one range
        for sh, r, c in sorted(hit):
            if g and g[-1][0] == sh and r - g[-1][2] <= 15: g[-1][2] = r
            else: g.append([sh, r, r, c])
        flags.append("- column S14 (developer-sql.md): " + ("該当の可能性 — SELECT/WITH/FROM のあるｾﾙ（文の範囲は dump で確認）: "
                     + ", ".join(f"{sh} [{a}-{b},{c}]" for sh, a, b, c in g) if g else "該当なし — 読まない"))
    M = [f"# MANIFEST {os.path.basename(wb)}", f"workbook: {wb}", f"read: {read}  (Read で読むのはこちら)", f"dump: {dump}  (ｽｸﾘﾌﾟﾄで処理するとき)",
         f"outline: {os.path.join(out, 'outline.txt')}  (見出しと行。参照するだけのｼｰﾄはここで節を探す)", f"digest: {os.path.join(dump, '_DELETED_DIGEST.txt')}",
         f"hidden: {os.path.join(dump, '_HIDDEN.txt')}", f"common-items (S5): {os.path.join(common, '07.共通項目取得.xlsx')}",
         f"scans: {', '.join(sorted(os.listdir(scans))) or '-'}  ({scans})", f"img: {img}" if os.listdir(img) else "img: -",
         f"layouts: {os.path.join(lay, 'INDEX.tsv')}  ({layout[0]})" if layout else "layouts: -", "", "## 索引・一覧"]
    M += [f"- {k}: {v[0]} ({v[1]})" for k, v in sorted(paths.items())]
    M += [f"- 画面項目辞書 subset {n}: {s} ({c}; 全件 {i})" for n, s, i, c in sorted(dicts)]
    lg = C("lookup_screen-name_08_機能定義書_ALL.tsv.log")
    if "screen-name list" in paths and os.path.exists(lg):
        bad = [x for x in open(lg, encoding="utf-8").read().splitlines() if re.search("NON-SCREEN-ID|HEADER-MISMATCH", x)]
        if bad: M += ["", "## naming に渡す行"] + bad
    if flags: M += ["", "## 該当時だけ読む節"] + flags
    sk = os.path.dirname(os.path.dirname(HERE))
    M += ["", "## 手順書の読む行"]
    for n in ["_shared/agent-guide.md"] + [f"{SHORT[k]}/SKILL.md" for k in SHORT if k in on]:
        with open(os.path.join(sk, n), encoding="utf-8") as f: M.append(f"{n}\t{show(ranges(f.read()))}")
    M += ["", f"## ｼｰﾄ（ﾌｧｲﾙ名は {pre[0] if pre else '?'}_<ｼｰﾄ名>.txt。ｼｰﾄ名の \\ / : * ? \" < > | は _）"] + summary + ["", "## 時間", ", ".join(f"{k} {v:.0f}s" for k, v in sorted(times.items(), key=lambda x: -x[1])) + f" / 全体 {time.time() - t0:.0f}s"]
    if failed: M += ["", "## 失敗（手で実行する）"] + [f"- {x}" for x in failed]
    txt = "\n".join(M) + "\n"
    with open(os.path.join(out, "MANIFEST.md"), "w", encoding="utf-8") as f: f.write(txt)
    print(txt)
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
