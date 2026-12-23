# Reference-master indexes: read a lookup table, not a whole workbook

> **Split note.** Which dictionary file an ID routes to, and how to read an index back (one record
> is not always one line), are in `agent-guide.md` — agents read that. This file is for whoever
> **builds** an index: format, struck entries, freshness, builders, subsetting.


`xlsx-excel-com-dump.md` covers the workbook **under review**. This file covers a reference master a
REV skill consults as ground truth. Those are large, they change rarely, and a check that only needs
to look up an ID needs two or three columns out of forty-odd — so for that shape of check, build a
small index once and let the agents read the index.

## What this file covers, and what it does NOT

| Reference master | How to read it |
|---|---|
| `82.画面項目辞書_<WG>.xlsx` | **Index it** — `scripts/build_dict_index.py` (`rev_prep.py` runs it, and the subset). |
| `<TableID>_<name>.xlsx` (ﾃｰﾌﾞﾙﾚｲｱｳﾄ) | **Not indexed** — read live with `scripts/live_dump.py --sheets "^ﾃｰﾌﾞﾙﾚｲｱｳﾄ$"`. |
| `06-06_DB一覧_<WG>.xlsx` | **Not indexed** — read live with `scripts/live_dump.py`. |
| `06-03_帳票一覧_<WG>.xlsm` | **Not indexed** — read live with `scripts/live_dump.py`. |
| `06-04_ﾌｧｲﾙ一覧_<WG>.xlsm` | **Not indexed** — read live with `scripts/live_dump.py`. |
| `09.区分名称_step2.xlsx` | `scripts/build_kbn_index.py` → JSON `{source, source-mtime-utc, source-length, groups}`. |

**Do not generalise the pattern to the other four yourself.** Each was tried and each hid a
structural trap that a hand-rolled index gets wrong silently:

- `06-06_DB一覧_<WG>.xlsx` carries **two overlapping table lists on two visible sheets** with
  different header labels — `作成状況一覧` (row 1, `ﾃｰﾌﾞﾙID`/`ﾃｰﾌﾞﾙ名`) and `DB一覧` (row 35,
  `ID`/`名称`) — and neither is a superset of the other. Indexing only the first drops the tables
  that appear solely in the second and reports them as unregistered. `design-doc-io-table-check`
  holds the measured counts and the source state they were taken at; they are not repeated here.
- A table-layout index has **one source file per table**, so the single-source freshness contract
  below does not apply to it and there is no agreed replacement yet.
- The table IDs a program cites include views and suffixed forms (`VXJCM004_31`, `TXJAM061WF`,
  `VXJCM004_31_ALL`); an index built from a `T`-only ID pattern silently omits them.

Four checks read this file today, all because they need `id → 画面項目名` (`design-doc-writing-rules` W1b too):
`design-doc-internal-consistency` (screen-item IDs registered in the dictionary),
`report-design-check` (the `画面項目ID` column on a 帳票設計書's print items — same dictionary, same
prefix routing, and a report's print labels routinely cite shared `XJZ`/`SJZ` items, so the
per-prefix routing below matters there too) and `file-output-spec-check` (the `画面項目ID` column on
a ﾌｧｲﾙ出力仕様書's ﾍｯﾀﾞｰ/段落ﾀｲﾄﾙ items — a 工程管理 file's header IDs are `XJC8xxx`/`SJC8xxx`, while
a 基準情報 file's are `XJA0xxx`/`SJA0xxx`, and both route by prefix exactly as below). `xlsx-db-column-check` and `design-doc-io-table-check`
read their masters (ﾃｰﾌﾞﾙﾚｲｱｳﾄ, DB一覧) live with `scripts/live_dump.py` — never the COM dump cache.

## Who builds the index: the orchestrator, once, before launching agents

An index is a shared artefact, exactly like the workbook dump. Build it in the orchestrating
session **before** any agent starts, and hand agents the path. One REV can need more than one — see
the routing section below — so "the index" throughout this doc means "each index you built".

**Never tell parallel agents to "build or reuse" it.** Several sibling skills can want the same
master in one REV; if two build it at once they write the same file concurrently and one of them
reads a torn index. Same reasoning as "dump once, share the text" in `xlsx-excel-com-dump.md`.

If you are a sub-agent and the index you were pointed at is missing or stale, **say so and stop** —
do not build it yourself, and do not fall back to opening Excel unless your prompt allowed it.

## Measured effect

Measured on `82.画面項目辞書_工程管理.xlsx` at source length 1,945,616 / mtime
`2026-09-09T09:30:29Z` — the masters are edited during a review cycle, so treat these as an order of
magnitude and re-measure if the numbers matter. The comparison is against the dump this check used
to take: the `XJC(*`/`SJC(*` sheets only, which is all any check ever read from this file (`改訂履歴`,
`Sheet1`, `翻訳リスト` are never used by any check; the whole workbook dumps to 4,771,257 chars):

| Artefact | Chars | Est. tokens |
|---|---:|---:|
| Scoped 2-sheet dump (the previous approach) | 4,215,115 | ~1,318,000 |
| Index of the same two sheets | 56,333 | ~28,200 |
| Index subset to the 106 IDs one program cites | 2,227 | ~1,100 |

**46.7x smaller by tokens, and ~1,200x once subset.** Token estimates use ASCII÷3.5, half-width
katakana×1.0, full-width×0.9, other×1.0 — the same method throughout this repo; character counts are
exact. Note the character ratio (74.8x) and the token ratio (46.7x) differ: the dump is mostly ASCII
coordinate tokens, which are ~3.5 chars each, while the index is mostly Japanese names.

## Format: sectioned CSV

One record per line, hierarchy carried by `#` comment lines rather than repeated columns:

```csv
# index: screen-item-dictionary
# source: 82.画面項目辞書_工程管理.xlsx
# source-mtime-utc: 2026-09-09T08:08:21.9838183Z
# source-length: 1945178
# columns: id,name
# sheet: XJC(工程)
XJC8046,管理No
MENUXJCP00,工程管理
# sheet: SJC(工程)再開発追加分 
SJC8613,【対象不良内容(履歴)】
SJC8614,YOTO
```

The `source-mtime-utc` / `source-length` above are one real snapshot, and **not** the same state the
"Measured effect" figures were taken at — the file is edited during a review cycle, so two runs
legitimately disagree. Copy the format, never the values. `source-mtime-utc` is
whatever `LastWriteTimeUtc.ToString('o')` produced, sub-second digits included, because that exact
string is what the freshness check compares.

**Why this shape and not a Markdown table.** Measured on the 2,215-record 基準情報 dictionary,
carrying identical information: MD table 24,888 tokens, flat CSV repeating sheet/group on every row
38,867 (+56%), **sectioned CSV 20,894 (-16%)**. Flat CSV is the worst of the three — do not
"simplify" the section headers into columns.

The bigger reason is correctness. A Markdown table cannot represent a value containing `|` or a
newline, and its ` | value | ` convention silently strips leading and trailing whitespace. In the
工程管理 dictionary's ID and name columns alone there are **2 values containing a newline and 18 with
significant leading/trailing whitespace** (`'品目ﾏｽﾀ無し及び特殊作業ﾘｽﾄ '`, `'  /  /  '`,
`'  月  日'`). Those trim to something else, and a name-match check then reports a mismatch that does
not exist. CSV with proper quoting is lossless for all of them.

**Quoting rule — RFC4180 plus one extension.** Quote a value when it contains a comma, a double
quote, CR or LF, **or when it has leading or trailing whitespace**. The last clause is not in
RFC4180 and is not optional here: most parsers strip unquoted surrounding spaces, which is precisely
the data loss above. Escape an embedded double quote by doubling it.

```powershell
function CsvQ($s) {
    if ($null -eq $s) { return "" }
    $t = [string]$s
    if ($t -match '[",\r\n]' -or $t -ne $t.Trim()) { return '"' + $t.Replace('"','""') + '"' }
    return $t
}
```

## Struck-through and grayed-out entries

A retired dictionary entry must not count as registered, or the check reports "this ID exists" about
something the design has withdrawn. Apply the same cascade as the workbook dump: ask the whole
`UsedRange` once and only walk cells when it comes back mixed.

**A partially-struck cell (`Font.Strikethrough` returns `DBNull`) is NOT a dead entry.** In this
project it is overwhelmingly an entry **renamed in place** — the old name struck through, the new
one typed next to or below it in the same cell. Treating `DBNull` as dead drops the whole row, and
the check then reports a live, registered entry as unregistered.

That is not hypothetical. The rule was written the other way first, and on one program's REV it
produced a false "帳票一覧未登録" finding for two of that program's own reports (`RSJC033`,
`RSJC035`) — the registry rows existed, they had merely been renamed in place — and three separate
agents repeated it. In this dictionary the same shape occurs on `SJCRSJC006`
(raw `現品票識別ｶｰﾄﾞ(共通)`, live `識別ｶｰﾄﾞ(共通)`).

Reconstruct the live remainder character by character, exactly as the workbook dump does, and drop
the row only when the **key** cell has no live text left:

```powershell
function IsGray([double]$argb) {
    $r = [int]$argb -band 0xFF; $g = ([int]$argb -shr 8) -band 0xFF; $b = ([int]$argb -shr 16) -band 0xFF
    return (($r -eq $g) -and ($g -eq $b) -and ($r -gt 80) -and ($r -lt 220))
}
# $null = the cell is dead (fully struck, gray, or nothing left once struck runs are removed).
function LiveText($cell) {
    $raw = "$($cell.Value2)"
    $col = $cell.Font.Color
    if (-not ($col -is [System.DBNull])) { if (IsGray $col) { return $null } }
    $s = $cell.Font.Strikethrough
    if ($s -is [System.DBNull]) {
        $lv = ""
        for ($i = 1; $i -le $raw.Length; $i++) {
            $ch = $cell.Characters($i, 1)
            if (-not $ch.Font.Strikethrough) { $lv += $ch.Text }
        }
        if ($lv.Trim().Length -eq 0) { return $null }
        # Removing the struck old value can leave the line break that separated it from the new
        # one, so the result starts with "\n". Strip leading/trailing CR/LF from a RECONSTRUCTED
        # value only. Never strip spaces — see the significant-whitespace values above.
        return ($lv -replace '^[\r\n]+','' -replace '[\r\n]+$','')
    }
    if ($s -eq $true) { return $null }
    return $raw
}
```

Measured on this file: 1 entry retired outright and 1 renamed in place, out of 3,288.

## `Value2` is UsedRange-relative; `Cells.Item` is sheet-absolute

`$used.Value2` is indexed from 1 **within the UsedRange**, but `$sheet.Cells.Item(r,c)` is absolute
on the sheet. Mixing them reads a *different cell* on any sheet whose UsedRange does not start at
`A1`, with no error.

This bites here specifically: in `82.画面項目辞書_工程管理.xlsx` the **`XJC(工程)` sheet's UsedRange
starts at column B** (`SJC(工程)再開発追加分 ` starts at A). A builder that takes values from the
array and asks `Cells.Item` about formatting was testing strikethrough one column to the left for
every one of that sheet's 1,460 rows.

Compute the origin offset once per sheet and apply it to every absolute access:

```powershell
$r0 = $used.Row - 1
$c0 = $used.Column - 1
$cell = $sheet.Cells.Item($r + $r0, $c + $c0)     # $r,$c are array (UsedRange-relative) indices
```

For the same reason, **column positions resolved from the array are array-relative**. In this file
the 画面項目ID group sits at array column 3 on `XJC(工程)` and array column 4 on
`SJC(工程)再開発追加分 ` — which is the *same* absolute column 4 on both, seen through different
offsets. Resolve by label, use the label's array index for values, and add the offset for formatting.

## Freshness: rebuild when the source file changes

The index carries `# source-mtime-utc` and `# source-length` from the source workbook. Before using
it, stat the source and compare both; if either differs, or the index does not exist, rebuild. This
is the same contract as the `xlsx-dumps` cache, and it matters more here — these masters are edited
during a review cycle, and a stale dictionary produces "unregistered ID" findings for IDs somebody
added yesterday. Never reuse an index without the check.

```powershell
function Test-IndexFresh($indexPath, $sourcePath) {
    if (-not (Test-Path -LiteralPath $indexPath)) { return $false }
    $src  = Get-Item -LiteralPath $sourcePath
    $head = Get-Content -LiteralPath $indexPath -TotalCount 8 -Encoding UTF8
    $m = ($head | Where-Object { $_ -like '# source-mtime-utc: *' }) -replace '^# source-mtime-utc: ',''
    $l = ($head | Where-Object { $_ -like '# source-length: *' })    -replace '^# source-length: ',''
    # compare as values: an index written by Python (isoformat, 6 fractional digits) never string-equals
    # PowerShell's 'o' format (7 digits), so a string compare rebuilds it on every run
    if (-not $m -or -not $l) { return $false }
    $built = [DateTimeOffset]::Parse($m).UtcDateTime
    return ([Math]::Abs(($built - $src.LastWriteTimeUtc).TotalSeconds) -lt 1) -and ($l -eq [string]$src.Length)
}
```

**This works only for an index built from ONE source file**, where both header lines sit in the
first 8 lines. An index aggregating many sources needs a different contract — which is one of the
reasons the table-layout index is not in this file yet.

Cache root: `<user home>\.claude\skills\_cache\reference-index\`, one file per artefact with its own
extension: dictionary indexes `idx_<kind>_<source file stem>.csv` (e.g.
`idx_screen-item-dictionary_82.画面項目辞書_工程管理.csv`), the 区分名称 index `.json`
(`build_kbn_index.py`), and the folder-wide lookups `.tsv` (`build_screen_list.py`, `build_kind_table.py`).

**A program subset does not live in the cache.** It is per-REV, not per-source, so write it beside
that run's dump as `subset_<index file stem>.csv`. Keep the two apart deliberately: a subset copies
the index's `#` header verbatim, so `Test-IndexFresh` passes on it just as it does on the full index
and cannot tell you which one you are holding — only the path can.

## Builder: screen-item dictionary (`82.画面項目辞書_<WG>.xlsx`)

Inputs: `$DictPath`, **one** `82.画面項目辞書_*.xlsx` (route with the table above; call the builder
once per file). Returns the index path, building it only if the cached one is stale.

`python scripts/build_dict_index.py <82.画面項目辞書_X.xlsx> <out.csv> [--check]` implements everything in this section (no Excel). Checked
2026-12-23 against the indexes built by hand before it: 共通 (1,340 records, 23 retired) and 工程管理 (3,668, 2 retired)
identical. The rest of the section is why it does what it does; read it only to change the script.

Three things about this file's structure, each of which produces a plausible-looking but useless
index if you get it wrong:

**The ID is two columns concatenated.** Row 6 carries the group headers (`画面項目ID`, `画面項目名`),
row 7 the sub-headers (`ＩＤ`, `連番`, `日本語`, `ベトナム語`). The 画面項目ID group spans the `ＩＤ`
column (a category: `MENU`, `XJC`, `SJC`) and the `連番` column (the rest: `8046`, `GXJC101A`,
`XJCP00`). What a design doc cites is the two joined: `XJC` + `8046` = `XJC8046`,
`MENU` + `XJCP00` = `MENUXJCP00`. Reading either column alone gives you IDs that appear in no design
doc at all — confirmed by building it wrong first, which produced a 3,349-row index full of
`MENU,工程管理` rows and no `XJC8046` anywhere.

**Resolve the columns by label, never by a fixed position** — and read the offset section above,
because the two sheets' array positions differ while their absolute positions do not.

**Find the dictionary sheets by their header, not by their name.** Every real dictionary sheet, in
every WG's copy, has the identical layout — `画面項目ID` / `画面項目名` on row 6 at absolute columns 4
and 6, and `ＩＤ` / `連番` / `日本語` / `ベトナム語` on row 7 at absolute columns 4-7. Confirmed on all
five files, so **one builder handles all of them and no per-file dump method is needed**:

| Dictionary | Dictionary sheets | Index records | Retired | Other visible sheets |
|---|---|---:|---:|---|
| `_共通` | `XJZ(共通_JAGUR)`, `SJZ(共通_刷新)` | 1,340 | 23 | `改訂履歴` |
| `_基準情報` | `XJA(基準_JAGUR)`, `SJA(基準_刷新)` | 2,315 | 4 | `改訂履歴` |
| `_工程管理` | `XJC(工程)`, `SJC(工程)再開発追加分 ` | 3,288 | 1 | `改訂履歴`, `Sheet1`, `翻訳リスト` |
| `_品質管理` | `XJD(品質_JAGUR)`, `SJD(品質_刷新)` | 1,705 | 6 | `改訂履歴` |
| `_受注出荷` | `XJB(受注)`, `SJB(受注)` | 2,378 | 13 | `改訂履歴` |

"Index records" is after dropping strikethrough-retired entries, so it is the size the builder
writes; "Retired" is what it dropped. Counts drift as the masters are edited — the 2,215-record
基準情報 figure quoted under *Format* above is an earlier measurement of that same file, not a
contradiction.

The 品質管理 and 受注出荷 copies also carry sheets named after *other* WGs — `XJZ(共通)`, `XJA(基準)`,
`XJC(工程)` and so on — which are small `A2:K16` scraps, not dictionaries. **They are all hidden**, so
skipping non-visible sheets already excludes them; that is why the table above lists only `改訂履歴`.
Do not rely on their staying hidden, though: header detection excludes them either way.

A sheet-name pattern is what fails here. A hard-coded `XJC(*`/`SJC(*` matches nothing at all in
**four of the five** files — every copy but 工程管理 names its sheets differently, and the scrap
sheets that would have matched are hidden. The loop then never runs, a header-only index is written
with no error, and downstream that reads as "every ID unregistered", or, once subset, as no findings
at all. A per-WG substitution fixes only the file you thought about; the names vary in ways
(`_JAGUR`, `_刷新`, a trailing space) that are not guessable from the WG name.

So walk every visible sheet, keep the ones whose header pair resolves, **skip** the ones whose does
not, and **throw when a whole file yields zero dictionary sheets**. Header detection picks exactly
the two right sheets in all five files, with nothing to configure. Probe the header band before
pulling the sheet's values: `翻訳リスト` alone is 7,042 rows that would be read and discarded.

This also disposes of the closed-pattern trap the name-matching approach carried (`"SJC(*)"` failing
against `SJC(工程)再開発追加分 `, trailing space included) — there is no pattern left to close.

Rows where the `連番` cell is empty are group separators (`ﾒﾆｭｰ`, `機能`, `ﾎﾞﾀﾝ`, `帳票`, `項目` …)
or unused placeholder rows — skip them on that test alone; do not try to detect section headings by
their text.

## Subset to the program before handing the index to an agent

The index is the artefact you cache; it is not necessarily what an agent should read. For one
program's REV, filter it to the IDs that program actually cites — 106 of 3,288 records on
`SXJCB147`, ~1,100 tokens instead of ~28,200 (measured with the earlier, narrower ID filter that the
paragraph below replaces; the token intersection can only widen a subset). Select those records
**keeping multi-line records whole**.

Run this **once per index** — a program citing both its own WG's items and shared `XJZ`/`SJZ` ones
has two indexes and gets two subsets. `$tok` is built from the dump and does not change between
them, so hoist it out of the loop if you are subsetting more than one.

Verified end to end against the real 工程管理 index: an ID abutting Japanese
(`画面項目SJC0600の値`), a full-width one (`SJCGSJC30８A`), a `MENU` one, the two multi-line records
and the comma-in-name record all come through intact, and the IDs that appear only in
`_DELETED_DIGEST.txt` are correctly left out.

**Scan only the sheet dumps, never the whole dump directory.** `$dump\*.txt` also matches
`_DELETED_DIGEST.txt`, whose whole purpose is to hold the content the live dump *removed* — on
`SXJCB147` that digest contributes 166 IDs, **101 of which the program does not cite in any live
cell**. Subsetting on it re-imports the struck-through references that the live dump exists to keep
out, inflates the subset from 106 records to 207, and invites exactly the "reasoning about deleted
text" finding that `xlsx-excel-com-dump.md` warns about. Filter the `_`-prefixed auxiliary files out.

**Do not filter with a regex for the ID's shape.** The obvious `\b(XJC|SJC)[0-9]{4}\b` is wrong
three ways, silently every time:

- **Too narrow.** An ID is `ＩＤ`+`連番` joined, so `MENUXJCP00`, `XJCGXJC101A` and `SJCRSJC006` (the
  renamed-in-place example above) are all real IDs. On 工程管理, **179 of 3,288 records (5.4%)** have
  a form that pattern cannot match.
- **`\b` does not fire against Japanese.** .NET counts kana and kanji as word characters, so
  `管理No：XJC8046` and `【SJC8613】` match while `画面項目SJC0600の値` yields nothing at all.
- **It bakes in one WG's prefixes**, so it needs editing per index — exactly the mistake the routing
  section exists to prevent.

Intersect the dump's word-runs with the IDs the index already holds instead. The index is the
authority on what an ID looks like, so there is nothing to guess: a run bounded by Japanese text is
still extracted as its own run, a non-dictionary token like the table ID `TXJCM003` simply is not in
the index and cannot match, and the same code subsets every WG's index unchanged.

**Include full-width alphanumerics in the run, not just ASCII.** `SJCGSJC30８A` on
`SJC(工程)再開発追加分 ` row 60 carries a full-width `８`; an ASCII-only class splits it into
`SJCGSJC30` and `A` and the record can never be selected. It is one ID in 3,288 and very likely a
data-entry slip in the dictionary — but a subsetter that silently drops it is how such a slip stays
invisible. `０-９`, `Ａ-Ｚ` and `ａ-ｚ` cover the full-width digits and
letters. (No dictionary ID is shorter than 7 characters, so the `{4,}` floor is safe.)

`python scripts/build_dict_index.py --subset <index.csv> <dump_dir> <subset.csv>` does all of this.

Hand the agent **both paths** — the subset to read whole, the full index to grep. A record count
cannot stand in for the full index: it says nothing about whether any particular ID is in there.

And be explicit with the agent about what a miss means, because the intuitive reading is backwards.
The subset is the full index filtered by the IDs found in this program's dump, so an ID the program
cites that is missing from the subset already **is** the unregistered-ID finding — not "this program
does not use it". The full index is the confirmation step, not a separate question: one grep
separates "genuinely absent from the dictionary" (the finding) from "absent from the subset because
the ID pattern above did not match its form" (a subsetting gap — report it, but it is not a design
defect). Telling the agent to suppress subset misses disables the only finding this check produces,
since by construction every cited-and-registered ID is already in the subset.

## What still needs the full workbook

Do not index a reference file whose check genuinely reads prose: `05.ｼｽﾃﾑ共通設計書.xlsx` sections
cited by ※-notes, `07.共通項目取得.xlsx` delegation blocks (a get-item block is a structure, not a
lookup row), and `09.区分名称_step2.xlsx` group bodies beyond the code→name map. Read those **live**
with `scripts/live_dump.py` (never the COM `xlsx-dumps` cache — it keeps struck text), as for the
not-indexed masters at the top of this file.
Indexing is for ID→attribute lookups only.
