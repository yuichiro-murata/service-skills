"""W18 candidates: the TAB number of every accordion heading on the 画面設計書 sheets of one workbook.

Rule: 05.ｼｽﾃﾑ共通設計書, sheet 工程管理共通ﾙｰﾙ, 21)「ｱｺｰﾃﾞｨｵﾝのﾀﾌﾞ操作について」 (rewritten 2026/12/9, 改訂履歴 No.119).
Keep the screen's Z/N order and put each heading into the TAB order:
  1. the 「検索条件」 accordion at the top of a list screen -> last (after 表示件数/ﾍﾟｰｼﾞ送り);
  2. any other accordion -> top-down, the heading right before the items inside it.
design-doc-writing-rules W18 explains every verdict; this script only finds the candidates.

Reads the .xlsx as a zip with xlsx_zip.py (live text only: struck cells and runs are gone). Hidden sheets are read
too and marked 【非表示】. Never writes the workbook.

usage: python -I accordion_tab_scan.py <workbook.xlsx> [<workbook.xlsx> ...]

Output, one line per accordion heading (and one per W18e sheet), tab separated:
  book  sheet  [row]  heading  TAB=<value>  max=<largest TAB on the sheet>  top|mid|●  verdict  detail
verdict: OK | W18a | W18b | W18c | W18d | W18e | 要確認   (several verdicts on one heading are joined with " / ")
"""
import os, re, sys, unicodedata
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from xlsx_zip import iter_sheets

AREA = re.compile(r"^(共通|G\s*\d+\s*\))")              # matched on NFKC text of col 3
EVENT_ACC = re.compile(r"ｱｺｰﾃﾞ[ｨｲ]ｵﾝ\S{0,3}(閉開|開閉)を行う")  # Ⅳ: the event that opens/closes an accordion


def norm(s):
    return re.sub(r"\s+", "", s or "")


def tab_num(s):
    m = re.match(r"^(\d+)", unicodedata.normalize("NFKC", s or "").strip())   # 「32⏎※5」 -> 32
    return int(m.group(1)) if m else None


def parse_sheet(rows):
    """-> (items of Ⅴ in order, Ⅳ texts). item: r, area, name, attr, tab, t"""
    part = None; cols = None; area = None; items = []; events = []
    for r in sorted(rows):
        cells = rows[r]
        c2 = norm(cells.get(2, ""))              # never NFKC a heading: NFKC turns Ⅴ into V
        if c2.startswith("Ⅳ"):
            part = "4"; continue
        if c2.startswith("Ⅴ"):
            part = "5"; continue
        if c2.startswith("Ⅵ") or c2.startswith("Ⅶ"):
            if part == "5":
                break
            part = None; continue
        if part == "4":
            events += [(r, v) for c, v in cells.items() if c < 100 and v]
            continue
        if part != "5":
            continue
        labels = {norm(v): c for c, v in cells.items() if c < 100}
        if "画面項目名" in labels and ("TAB" in labels or "TAB順" in labels):
            cols = labels; cols.setdefault("TAB", labels.get("TAB順")); continue
        c3 = cells.get(3, "").strip()
        if AREA.match(unicodedata.normalize("NFKC", c3)):
            area = c3; continue
        if cols is None:
            continue
        if re.fullmatch(r"\d+", unicodedata.normalize("NFKC", norm(c3))):
            nc = cols["画面項目名"]                # a nested name sits one or two columns right of the header
            name = (cells.get(nc) or cells.get(nc + 1) or cells.get(nc + 2) or "").replace("\r", "").replace("\n", "⏎").strip()
            tab = norm(cells.get(cols["TAB"], ""))
            items.append(dict(r=r, area=area or "", name=name, attr=norm(cells.get(cols.get("属性", 17), "")),
                              tab=tab, t=tab_num(tab)))
    return items, events


def is_acc(i):
    return "accordion" in i["attr"].lower()


def common(i):
    return i["area"].startswith("共通")


def judge(items, events):
    out = []
    accs = [i for i in items if is_acc(i)]
    tabbed = [i for i in items if i["t"] is not None]
    mx = max((i["t"] for i in tabbed), default=None)
    n_num = len(tabbed); n_maru = sum(1 for i in items if i["tab"] == "●")
    maru = n_maru > 0 and n_num <= 1                     # ●-style sheet: first item 1, the rest ●
    # unnumbered middle headings each push every later number up one: count them before proposing "last"
    def _top(a):
        k = items.index(a)
        return not [i for i in items[:k] if not common(i) and i["t"] is not None]
    mid_missing = 0 if maru else sum(1 for a in accs if a["t"] is None and not _top(a))
    if not accs:
        hits = [(r, v) for r, v in events if EVENT_ACC.search(v)]
        if hits:
            r, v = hits[0]
            out.append((r, "-", "", "-", "", "W18e",
                        "Ⅳ がｱｺｰﾃﾞｨｵﾝを閉開しているのに Ⅴ に Accordion の行がない: " + v.replace("\n", "⏎")[:60]))
        return out, mx
    for a in accs:
        k = items.index(a)
        above = [i for i in items[:k] if not common(i) and i["t"] is not None]
        top = not above
        inside = []
        for i in items[k + 1:]:
            if i["area"] != a["area"] or is_acc(i):
                break
            inside.append(i)
        in_t = sorted(i["t"] for i in inside if i["t"] is not None)
        search = norm(a["name"]) == "検索条件"
        pos = "●" if maru else ("top" if top else "mid")
        v = []; d = []
        if a["t"] is None:
            if maru:
                if a["tab"] != "●":
                    v.append("W18a"); d.append("●の冊子: 見出しも ● にする")
            elif top:
                v.append("W18a" if search else "W18a/要確認")
                last = (mx or 0) + 1 + mid_missing
                d.append(f"21) 1. 最後 → {last}" + (f"（途中の見出し {mid_missing} 件の +1 を入れた後）" if mid_missing else "")
                         + ("" if search else "（検索条件以外の先頭: 1.=最後 か 2.=上から順 か）"))
            else:
                prev = above[-1]
                nxt = f"、中の最初 {inside_first(inside)}" if in_t else "（中は番号なし）"
                v.append("W18a")
                d.append(f"21) 2. 上の {prev['name']}={prev['t']} の次{nxt}、以降 +1")
                if in_t and prev["t"] + 1 > in_t[0]:
                    v[-1] = "W18a/要確認"
                    d.append(f"上の {prev['name']} の番号({prev['t']})が中の項目({in_t[0]})より後 — 1./2. のどちらで振るか")
        else:
            h = a["t"]
            dup = [i for i in tabbed if i is not a and i["t"] == h]
            if dup:
                v.append("W18d"); d.append("同じTAB: " + ", ".join(f"{i['name']}[{i['r']}]" for i in dup[:3]))
            if top:
                if h != mx or dup:
                    if search:
                        if h != mx:
                            v.append("W18b"); d.append(f"先頭の検索条件は最後(最大 {mx} より後)")
                    elif h != mx:
                        v.append("要確認"); d.append(f"先頭の {a['name']} が最後でない(最大 {mx})。GSJA501C/E は最後")
            else:
                pred = max((i for i in tabbed if i["t"] < h), key=lambda i: i["t"], default=None)
                if search and h == mx:
                    v.append("要確認")
                    d.append(f"上に入力項目({above[-1]['name']}={above[-1]['t']})があるのに最後。2. なら上の次。GXJC129A は 2.")
                else:
                    if in_t and h > in_t[0]:
                        v.append("W18c"); d.append(f"(i) 見出し {h} > 中の項目 {in_t[0]}")
                    if in_t:
                        between = [i for i in tabbed if h < i["t"] < in_t[0] and i not in inside]
                        if between:
                            v.append("W18c"); d.append("(ii) 見出しと中の項目の間に " + ", ".join(f"{i['name']}={i['t']}" for i in between[:3]))
                    if pred is None:
                        v.append("W18c"); d.append("(iii) 見出しが最小のTABだが上に番号付きの項目がある")
                    elif not (common(pred) or pred["r"] < a["r"]):
                        v.append("W18c"); d.append(f"(iii) 直前のTAB {pred['name']}={pred['t']}[{pred['r']}] が見出しより下")
        out.append((a["r"], a["name"], a["tab"] or "空", pos, "", " / ".join(dict.fromkeys(v)) or "OK", "; ".join(d)))
    return out, mx


def inside_first(inside):
    i = min((i for i in inside if i["t"] is not None), key=lambda i: i["t"])
    return f"{i['name']}={i['t']}"


def scan(path):
    lines = []
    book = os.path.basename(path)
    for name, state, rows in iter_sheets(path, include_hidden=True, max_col=100):
        if not name.startswith("画面設計書"):
            continue
        items, events = parse_sheet(rows)
        res, mx = judge(items, events)
        tag = "【非表示】" if state != "visible" else ""
        for r, head, tab, pos, _, verdict, detail in res:
            lines.append("\t".join([book, tag + name, f"[{r}]", head, f"TAB={tab}", f"max={mx}", pos, verdict, detail]))
    return lines


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    out = sys.stdout
    if hasattr(out, "reconfigure"):
        out.reconfigure(encoding="utf-8", newline="\n")
    for p in sys.argv[1:]:
        for line in scan(p):
            out.write(line + "\n")
