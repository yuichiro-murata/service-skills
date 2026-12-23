# REV agent guide — what every check agent needs, and nothing else

This is the one shared document every single-program check skill reads. It replaces the
boilerplate each SKILL.md used to repeat, and it carries the parts of the dump and index docs that a
check agent actually uses. The heavy material — how to *produce* a dump, how to recover a crashed
Excel, how to *build* an index — stays in the orchestrator docs, so an agent handed a ready dump does
not pay for it.

## Which document to read

| You are… | Read |
|---|---|
| A check agent handed a ready dump (normal case under `rev-program-review`) | **This file only.** |
| A check agent that must read a **reference master** (ﾃｰﾌﾞﾙﾚｲｱｳﾄ, `04.ﾒｯｾｰｼﾞ管理_*`, `05.ｼｽﾃﾑ共通設計書`, `06-0x_*一覧_*`, `07.共通項目取得`, …) | This file. Read the master **live** with `scripts/live_dump.py <master> <out_dir> --sheets <regex>` (see "Reading a reference file yourself"). **Never** use the COM cross-session cache in `xlsx-excel-com-dump.md` for a master — it writes raw `Value2` with struck text included, and layouts carry struck cells too (TXJCM006 `[81,40]`). One out_dir per master (or `--prefix`, which also names the digest `_DELETED_DIGEST_<prefix>.txt`); anchor `--sheets` (`^ﾃｰﾌﾞﾙﾚｲｱｳﾄ$` — unanchored also matches `旧ﾃｰﾌﾞﾙﾚｲｱｳﾄ`, `JAG_…`, `…_20251002時点`); `--max-col` for very wide registries. `ｼｽﾃﾑ共通設計書.工程管理共通ﾙｰﾙ` → `05.ｼｽﾃﾑ共通設計書`. Prebuilt-lookup builders: `scripts/build_kbn_index.py` (区分名称), `scripts/build_screen_list.py` (screen names), `scripts/build_kind_table.py` + `scripts/kind_consistency.py` (入力可文字種, writing-rules W1f), `scripts/build_zoom_list.py` (zoom ledger, W7), `scripts/build_program_list.py` (program names, W8), `scripts/build_param_index.py` (sub-program 引数/戻り値 and screen (1)ﾊﾟﾗﾒｰﾀ定義 and callers, internal checks 12 and 18). `scripts/xlsx_zip.py` is a Python helper (`from xlsx_zip import iter_sheets`; no command line) that reads live cell text straight from the zip in seconds — visible sheets unless `include_hidden=True`, struck/gray cells and struck runs dropped, merged non-anchor cells skipped; unlike `live_dump.py` it does not drop a rich-text cell whose live runs are all gray, and time cells come back as day fractions. Use it when you only need a few cells of a reference workbook. |
| The orchestrator, or a standalone run that must dump the **target workbook** itself | This file; the dump is `scripts/live_dump.py`. `xlsx-excel-com-dump.md` only when that fails and COM is needed. |
| Anyone building a reference index (画面項目辞書 …) | `reference-index.md` (builders, freshness, subsetting). Reading an index is covered below. |
| `design-doc-formatting-consistency` | Additionally `xlsx-formatting-scan.md`. |

All `_shared/*.md` files ship **inside this plugin** (`<plugin root>/skills/_shared/`), not under
`~/.claude/skills/_shared/`. If a path doesn't resolve, glob `**/rev-skills/**/skills/_shared/<file>`
and read the **marketplace** copy (`.claude/plugins/marketplaces/rev-skills/...`) — the
`.claude/plugins/cache/...` copies lag behind it.

## The prep manifest

Under `rev-program-review` your prompt names a `MANIFEST.md` written by `scripts/rev_prep.py`. Read it first. **What it lists
is already done — do not run it again**: the dump, the indexes and lookups, `scans/` (the output of `marking_scan.py`,
`accordion_tab_scan.py`, `kind_consistency.py`, `sheet_fills.py`, `format_extract.py`) and `img/` (`extract_images.py` over every design
sheet, hidden ones included). Wherever a SKILL.md says to run one of those scripts or to extract the pictures, open the listed output
instead; run the script yourself only when there is no manifest (standalone) or the file is missing from it. A 「該当なし — 読まない」 line
means that section's file has nothing to do on this workbook. Everything else in the SKILL.md applies unchanged.

- **`layouts/INDEX.tsv`**: every ﾃｰﾌﾞﾙﾚｲｱｳﾄ file whose `A6` is a table ID of this workbook, already dumped as `live_dump.py <file>
  <out>/<ID> --sheets "^ﾃｰﾌﾞﾙﾚｲｱｳﾄ$" --prefix <ID>` would, in the `dump/` format (a view also has its `SQL` sheet). Do not search for or dump these again. It lists
  candidates, order 1 first; which one counts is still decided by `xlsx-db-column-check` step 3. A table the workbook does not name
  (reached through 07 or a view's SQL) is not in it: dump that one yourself.
- **corpus text**: is a wording or notation house usage? `python <plugin>/skills/_shared/scripts/corpus_text.py --grep <that path> --exclude
  <program ID> "<written form>" "<your correction>" …` (`re:` before a regex) counts it over the WG's PHASE books and, apart, the
  self-check workbook, in seconds. Never loop over the PHASE workbooks yourself.
- Other masters: `live_dump.py` keeps what it has read, so your own call on a registry returns in about a second.

## Read in batches

Every round trip sends the whole context again. The `PSJCO405` REV (2026-12-21) made 1,029 of them with 1.15 calls each, re-read 200
million tokens, and ran into the usage limit with 5 of 17 agents unfinished; read in batches, the typo check of the same workbook took 17
round trips instead of 85 and found 10 of the earlier 11 defects plus 17 others. So put every call that does not wait for another's result
**into one turn**:

- First turn: `MANIFEST.md`. Second turn: this file and all of your SKILL.md, by the line ranges it lists (each fits one Read).
- **The sheets your check reviews**: whole, by the listed ranges, up to about 4 full ranges (80k tokens) a turn, in the order your pass
  prescribes. In the same turn append what the last batch settled to `progress.md` (below): the context is summarised at about 360k tokens.
- **A sheet you only look things up in** (the 画面設計書 for an 更新条件表 check, a sibling's book, a master): not whole. Batching changes how
  the reads are sent, not how much is read. Find the sections in the manifest's `outline.txt` or with Grep, then take all of them in one call:
  `dump_cells.py <dump file> 95-260 560-800 1744`. One command shows at most 30,000 characters.
- Look up many IDs, tables or phrases, and re-check many cited cells, with one script or one command, not one call each. Never `sleep` for a job that the harness
  reports when it ends.

## Keep a progress file

A long check outgrows the context: on `PSJCO405` (2026-12-21) 11 of 17 agents were summarised midway, then read their SKILL.md and
the dump again, and whatever the summary left out was gone. So keep `<your work folder>/progress.md` and append to it **as soon as an
item is settled**: a finding (cell, quoted text, rule, basis) or 「<check no.> <sheet> 確認済み・指摘なし」. After a summary, read that file
first and go on with what it does not list, re-reading only the SKILL.md sections still open. It is your own file: never open the
other pass's.

## Rules common to every check skill

**Scope selection comes first.** When the user asks to REV a single program's design-doc workbook
without naming specific checks, `rev-program-review` is the entry point: it presents the
single-program checks as a checkbox list, runs only the selected ones as one combined pass, dumps the
workbook once up front and shares the text with every check. Do not unconditionally launch all of
them yourself, and do not post a per-check status update — the combined report is posted once, after
every selected check has finished. A check skill runs on its own only when it was one of the selected
checks, or when the user asked for that check by name.

**Called from `rev-program-review`?** The workbook is already dumped and the scope already chosen:
read the dump paths you were given, don't re-dump, don't launch other checks. **Standalone?** Then
you are your own orchestrator: dump the target with `scripts/live_dump.py <workbook> <out_dir> --hidden` (no Excel
needed; `--hidden` because hidden sheets of the workbook under review are in scope — never pass it for a master), and build any index or lookup you need with the shipped builders / `reference-index.md`.

**Environment (this machine).**
- The Bash tool may be broken (`add_item ("\??\C:\Program Files\Git", "/", ...) failed`) — prefer PowerShell.
- `python` (CPython 3.13, openpyxl 3.1.5) works; `python3` is a Store stub. Write scripts with the
  Write tool and run `python <path>`.
- Cylance blocks running a `.ps1` file: pass PowerShell inline, or `Invoke-Expression (Get-Content … -Raw)`.
- Read a sheet with the Read tool from the manifest's `read/` (`[row] col=value | col=value`: the dump's cells with the row number
  written once; cite `[1022] … | 8=…` as `[1022,8]`; standalone: `dump_cells.py --read <dump_dir> <read_dir>`). **Parse in code only
  the files of `dump/`, and only through `scripts/dump_cells.py`** (`load()` groups tokens by `[r,c]`). A hand-written line-by-line parser drops every token after an
  in-cell newline — that produced a false 中 finding in a full REV (PSJCO501 `TSJCA311` row 70).
- Set `$env:PYTHONIOENCODING='utf-8'` before running python from PowerShell, or printing half-width
  katakana fails under cp932. `python -I` implies `-E` and ignores it: under `-I`, write results to a
  file opened with `encoding="utf-8"` instead of printing.
- **Write a script to a file and run the file.** A heredoc piped into `python -I -` may not reach its
  stdin in the Bash tool — python starts an interactive REPL, fails with `OSError: [WinError 123]` and
  edits it was meant to make silently do not happen (rev-followup-check validation, 2026-12-07). A
  script that rewrites a text file opens it with `newline=""` (or writes bytes): text mode on Windows
  turns every `\n` into CRLF and the whole file shows as changed in git.
- **Load a workbook with openpyxl only through `live_dump.fast_load(path)`** (`sys.path.insert(0, "<plugin>/skills/_shared/scripts")`).
  It gives the same cells, fonts and merged ranges as `load_workbook(data_only=True, rich_text=True)` in a third to a quarter of the
  time (PSJCO308 88 s → about 25 s) and opens `PXJCO130_ﾛｯﾄﾄﾚｰｽ.xlsx`, which plain openpyxl refuses (`There is no item named
  'xl/drawings/NULL'`). Reading only: pictures and merged borders are not loaded, and `save()` is blocked.
- The target is dumped with `scripts/live_dump.py` (no Excel needed; it reproduced an independent openpyxl implementation
  cell for cell on SXJCB147, 1,451 struck / 396 partial). Excel COM is the fallback when it fails on a workbook; the COM
  digest has another format (see "When to read `_DELETED_DIGEST.txt`").

**Don't dump or read `詳細設計*` sheets** — the development team's sheet, out of scope (the shared dump
skips them and records only their size). `design-doc-formatting-consistency` documents its own deliberate
exception note. **`*画面ｲﾒｰｼﾞ*` sheets are dumped and are design content** (since v1.26.0): the screen drawn
in cells, from which the 画面設計書's Ⅰ．画面ﾚｲｱｳﾄ picture is pasted. `design-doc-internal-consistency`
check 14 owns them; every other check leaves them alone unless its SKILL.md says otherwise. The cells
outside the drawn screen, deleted screens and leftovers on a 画面ｲﾒｰｼﾞ sheet are out of scope (designers'
answer 2026-10-02 No.19 — "leftovers" here means stray cells on the sheet; a whole leftover *sheet* is the
one-line rule below).

**Sheets whose name contains 参考 are wholly out of scope** (`《参考》画面項目遷移*`, `(参考)…`,
`【JAGUR】(参考)…`; my-review-skills チェック観点 「対象外のシート・範囲」, 20261019 ユーザー指示 PSJCB315; aligned
2026-12-07). No check reads them — not the cross-reference checks, not the typo check, not the machine
scans — and nothing found only there is reported, even when a spec sheet cites one for detail (`PSJCO306`
`更新条件表(TSJCD107)` `[378,2]` 「(参考)移動処理ｲﾒｰｼﾞ」ｼｰﾄ参照, `PSJCO307`, `PXJCO130`). They may stay in the dump; a
check that iterates over sheets skips them by name. Another sheet *referring* to one of them is judged on that sheet as
usual. A separator sheet (`参考用→`, `JAGUR参考資料→`) is excluded itself; the sheets after it are judged by their own names.

**Hidden sheets, rows and columns are in scope** (designers' answer 2026-10-06 No.95, adopted
2026-10-16). The target dump includes hidden sheets (summary line ends `hidden`/`veryHidden`), and
`_HIDDEN.txt` beside the digest lists them plus, per sheet, the hidden rows/columns that hold live text
(`画面設計書(GXJC128C)	ROWS 205-228`). Rules for every check:
- **Report, never skip.** What is hidden is easy to miss — a copy-source leftover, an old block — so a
  finding there is always reported, with **`【非表示】`** at the start of the finding text. It keeps the
  severity it would have on a visible sheet, except that 低 becomes 要確認 (the designer must decide
  whether the hidden part should exist at all). Check every cited cell against `_HIDDEN.txt` before writing
  the finding.
- **Hidden content is not evidence that something is live.** A table whose only 更新条件表 sheet is
  hidden, a button whose only event row sits in a hidden row, a message ID used only on a hidden sheet:
  judge the live (visible) design as if the hidden part were absent, and report the hidden part as its
  own 【非表示】 finding (「非表示のｼｰﾄ/行に…が残っている。不要なら削除、必要なら再表示」) — never let it
  satisfy a completeness check.
- **A hidden sheet that is a leftover or withdrawn** gets **one** 【非表示】 要確認 line per sheet (what it
  is, that it should be deleted or kept deliberately), not a full review of its content. **One check owns
  that line, by sheet type**: `更新条件表(…)` → `update-condition-completeness`; `帳票設計書(…)` /
  `ｽﾍﾟｰｼﾝｸﾞﾁｬｰﾄ(…)` → `report-design-check`; `ﾌｧｲﾙ出力/入力/入出力仕様書(…)` → `file-output-spec-check`;
  every other sheet (画面設計書, ﾁｪｯｸ処理設計書, 機能定義書, 画面ｲﾒｰｼﾞ, scratch copies) →
  `design-doc-internal-consistency`. No other check reports it or reviews its content (naming uses it
  only to judge that the doc type is absent). When the owning check is not in the run, the orchestrator
  writes the line itself from `_HIDDEN.txt` in Step 3.5. A leftover/withdrawn sheet is recognised:
  - by name — `bk_…`, `…_bk`, `…_BK`, `削除)…`, `…_削除`, `…(削除)`, `×…`, `不要…`, `…不要`, `old_…`, `…_old`,
    `JAGUR_…`, or an untouched template stub (`ﾌｧｲﾙ出力仕様書(FXJDXXX)`, `ﾌｧｲﾙ出力仕様書()`);
  - by content — its sheet title row (`Ⅰ．更新条件表` and the like, `[6,2]`) is struck (`_DELETED_DIGEST`),
    or the table/file/report it specifies is not declared in 機能定義書 Ⅲ．入出力定義 (or is declared only
    with operations the sheet does not do — `PXJCO163` hidden `更新条件表(TXJCM004)` holds UPDATEs, Ⅲ gives
    TXJCM004 R only). Name that evidence in the line.
  Any other hidden sheet is reviewed like a visible one by every check (findings 【非表示】).
- **Hidden rows/columns.** A hidden row whose only live text is change history (a date + 担当 +
  追加/削除/修正 memo: `PXJCO128` `画面設計書(GXJC128C)` rows 205-228, whose body is struck and only
  `2022/5/7 ｺﾍﾞﾙｺTY` / `2023/12/19 日髙(230711)　削除` memos remain live) is not reported. A hidden row or
  two inside a live section is reported by the check that owns that section (a hidden 更新条件表 row →
  `update-condition-completeness`, a hidden Ⅴ row → `design-doc-writing-rules`). Hidden blocks that are an
  old copy of whole sections, and hidden text no check owns, are reported once per sheet by
  `design-doc-internal-consistency` ("Hidden leftovers"), all ranges in one line — the other checks do not
  repeat them. A live reference whose only target is hidden content is dangling.

**The dump is live** — struck/gray content is already gone; **do NOT run your own strikethrough/gray
scan** (font-size/merge scanning is `design-doc-formatting-consistency`'s separate job). The
orchestrator passes the per-sheet `dead=`/`partial=` counts in your prompt; quote them for the one-line
"excluded at dump time" note, and omit that line if none were given. See "Excluding struck-through / grayed-out rows" below for what that means and when to open
`_DELETED_DIGEST.txt`.

**Reporting conventions (all checks).** The output goes to the designer who owns the doc. Per finding:
the defect in one or two sentences, the exact sheet and cell (`[row,col]` in chat; the Excel 指摘一覧
converts to A1), the master file it was checked against when there is one, and a concrete fix when
obvious. Order by impact. Mark a judgment call (a convention that might be deliberate, a cross-WG
reference you couldn't verify) as needing the designer's confirmation rather than asserting it.
Omit: "確認済み・問題なし" lines, tallies of what was checked, and narration of your own process. The
one exception: a section or master you could not check at all — one line, because that is a coverage
gap the designer should know about.

**共通ﾕｰｻﾞｰ — findings that assume 作業者ｺｰﾄﾞ is NULL go only to the programs that use it** (my-review-skills
チェック観点 2026-11-04; 回答 20261023 PSJCO304 No.34; PH3 共通外注想定 2026/9/9 確認). Logged in as the 共通ﾕｰｻﾞｰ, a user
has no 作業者ｺｰﾄﾞ (`ﾛｸﾞｲﾝ情報.作業者ｺｰﾄﾞ` is NULL). A finding that rests on that — a key or NOT NULL column (ﾕｰｻﾞｰID,
登録者, 更新者) set from `ﾛｸﾞｲﾝ情報.作業者ｺｰﾄﾞ` alone with no fallback, a 検索条件 or a callee's 省略不可 argument fed by
it, a 権限 check keyed on it — is raised only for these programs; elsewhere the user always has one, so it is not a
finding (do not soften it to 要確認 either):
- PH2: `PSJCO201` ﾛｯﾄｶｰﾄﾞ発行 (A・B画面), `PSJCO302` 製造ﾛｯﾄNo別進捗状況照会, `PSJCO501` 送品案内入力, `PSJCO502` 納品案内入力,
  `PSJCO503` 受入入力, `PSJCO504` 作業場移動, `PSJCO505` 送品納品実績照会, `PSJCO509` 受入入力(ﾓﾊﾞｲﾙ), `PXJCO121` ﾛｯﾄ作成,
  `PXJCO122` ﾛｯﾄ分割, `PXJCO123` ﾛｯﾄ統合, `PXJCO125` ﾛｯﾄ取消, `PXJCO161` 実績入力 (A・B画面), `PXJCO906` 不良項目入力 (A・B画面);
- PH3: `PXJCO152` 処置指示発行, `PSJCO205` 返品処置指示発行, `PXJCO124` ﾛｯﾄ振向け, `PSJCO306` 焼成入炉入力, `PSJCO307` 焼成ばらし
  入力, `PSJCO308` 焼成ｻﾔ詰め組み, `PSJCO309` 焼成入炉帳ｻﾔ組み, `PSJCO311` 設備作業履歴入力, `PSJCO204` 不良ﾛｯﾄ統合 (共通PC で
  使う可能性あり), `PSJCO305` 【共通】着手前数量入力.
The PH3 ｲﾝｸ・部材・外注集計・QA・DMC programs (`PSJCO801` on) are undecided: not in the list, so no such finding.
The house fallback 「作業者ｺｰﾄﾞがNULLの場合はﾕｰｻﾞID」 (`PSJCO201` TXJAM100 `[16,36]`) is the cure on a listed program,
and a program off the list that writes it is not a finding either.

## Common reference files (where things live)

| Master | Path (under the Unicorn root) |
|---|---|
| ｼｽﾃﾑ共通設計書 (各ID採番, ﾌｧｲﾙ出力制御, 一覧表示制御, 区分 rules …) | `01_Doc\04_共通設計\05.ｼｽﾃﾑ共通設計書.xlsx` |
| 共通項目取得 (delegated get-item blocks) | `01_Doc\04_共通設計\07.共通項目取得.xlsx` — sheet `共通項目取得` plus WG sheets such as `共通項目取得(工程管理)`; search both, items migrate between them |
| 区分名称 | `01_Doc\04_共通設計\09.区分名称_step2.xlsx`, sheet `区分名称_STEP2～` only (see "区分名称/区分コード lookups" below) |
| ﾒｯｾｰｼﾞ管理 | `01_Doc\04_共通設計\04.ﾒｯｾｰｼﾞ管理_<WG>.xlsx` (`_共通` for XJZ/SJZ) |
| 画面項目辞書 | `01_Doc\04_共通設計\82.画面項目辞書_<WG>.xlsx` — read via an index |
| 機能一覧 / 帳票一覧 / ﾌｧｲﾙ一覧 / DB一覧 / ﾚｽﾎﾟﾝｽ一覧 | `01_Doc\06_システム設計書（一覧、管理台帳）\06-01_*` / `06-03_*` / `06-04_*` / `06-06_*` / `06-09_*` |
| ﾃｰﾌﾞﾙﾚｲｱｳﾄ / ﾌｧｲﾙﾚｲｱｳﾄ | `<nn>_<WG名>WG\07_データベース・ファイル設計書(仮)\` (e.g. `11_工程管理WG\…`, with `PH2`/`PH3`/`ファイルレイアウト` subfolders) and `01_Doc\07_データベース・ファイル設計書\` (flat level; `07_03_ファイルレイアウト\<nn>_<WG名>\` for files) |

Header labels in these registries are often spaced out with full-width spaces (`フ　ァ　イ　ル　名　称`):
**strip all whitespace, half- and full-width, before matching a label.**

## Reading a reference file yourself (openpyxl live read)

When a check reads a master directly (a registry, `07.共通項目取得`, `09.区分名称`), apply the same
"live" semantics as the dump — never compare against struck or gray text. **The easy way is the
script**, which implements every rule below and writes the shared-dump format:

    python <plugin>/skills/_shared/scripts/live_dump.py <master.xlsx> <out_dir> --sheets "<regex>"

and then `dump_cells.py` to read the result. Write your own code only when you need cells the
script skips (hidden sheets: `--hidden`). The rules, for that case:

- `live_dump.fast_load(path)`; `openpyxl.load_workbook(path, data_only=True, rich_text=True, read_only=True)` also keeps rich text
  (openpyxl 3.1.5, verified on `PXJCO101` `[620,31]`) and is much faster, but has no `merged_cells` —
  so the formatting scan must not use it.
- **Merged ranges**: openpyxl returns `None` for every non-anchor cell. Keep it that way — Excel can
  store hidden values there (SXJCB147 `G704:P704` all hold `YOTO`), and the COM dump now drops them too.
- **Cell-level**: `cell.font.strike` → dead; font colour gray (`rgb` with r = g = b and 80 < r < 220)
  → dead. Theme-colour grays are not detected by this test; that is an accepted gap.
- **Rich text** (`CellRichText`): a `TextBlock` with its own font **overrides** the cell font
  (`strike is None` there means *not* struck); a bare `str` part has no run properties and
  **inherits** the cell font. Drop struck runs; judge gray for the **whole cell only** (dead when every
  unstruck run is gray) — partly-gray text is pasted SQL syntax colouring in this corpus, never a deletion
  (205 cells, e.g. `PSJCO308` `GSJC308A` `[451-456,61]`), and dropping those runs corrupts the SQL.
- **A partially-struck cell is a rename in place, not a dead row** — keep its live remainder; drop a
  registry row only when its **key** cell (the ID) has no live text left.
- Dates come back as `datetime`; compare as values, not as the Excel serial.

## Reading a reference index or a prebuilt lookup

The orchestrator builds indexes (`reference-index.md`) and folder-wide lookups (the 区分名称 index,
the screen-name list) and names their paths in your prompt. For the 画面項目辞書 you may get a
**subset** for this program (read whole), the **full** index (grep it), or both. An ID absent from
the subset is the "unregistered" finding — confirm with one grep of the full index before reporting.
**If your prompt names a prebuilt file and it is missing or stale, say so and stop.** If your prompt
says nothing was prebuilt (or you run standalone), build what your check needs yourself, as the
check describes.

### Which dictionary file: route by the ID's own prefix, not by the reviewing WG

`82.画面項目辞書_*.xlsx` is split by JOBコード, not by who is doing the review. A 工程管理 program that
puts a shared item on its screen cites an `XJZ…`/`SJZ…` ID, and that ID is registered in
`82.画面項目辞書_共通.xlsx` — it is not in `_工程管理` at all. Look for it there and you report a
registered item as unregistered.

| ID prefix | Dictionary file (under `01_Doc/04_共通設計/`) |
|---|---|
| `XJZ` / `SJZ` | `82.画面項目辞書_共通.xlsx` |
| `XJA` / `SJA` | `82.画面項目辞書_基準情報.xlsx` |
| `XJB` / `SJB` | `82.画面項目辞書_受注出荷.xlsx` |
| `XJC` / `SJC` | `82.画面項目辞書_工程管理.xlsx` |
| `XJD` / `SJD` | `82.画面項目辞書_品質管理.xlsx` |

A `MENU`-prefixed ID carries its routing prefix immediately after `MENU` — `MENUXJCP00` → 工程管理,
`MENUXJZP00` → 共通.

This is the routing rule `04.ﾒｯｾｰｼﾞ管理_*.xlsx` already follows: a
foreign prefix routes to that other WG's own file, **never** to a same-named sheet embedded in the
copy you happen to have open. In this file that matters twice over, because the sheets the 品質管理
and 受注出荷 copies carry under other WGs' names are not dictionaries at all — see the builder's
sheet table in `reference-index.md`.

**Build one index per dictionary file the program's IDs route to — never one merged index.** The
freshness contract below is single-source: a merged index has no meaningful `# source-mtime-utc`.
Collect the distinct prefixes from the program's dump, build an index for each file they name,
subset each, and hand the agent all of them. Most programs touch one or two files. The builder needs
no per-file configuration — it locates dictionary sheets by their header, so the same call handles
every one of the five.

### Reading the index back: one record is not always one line

Because the format is lossless, a value containing a newline makes **one record span several
physical lines**. In the 工程管理 dictionary index that is 2 records (`SJC7009`, `SJC0633`) spread
over 6 extra physical lines, and one more record has a comma inside its quoted name
(`SJC0600,"0001～ZZZZ (0～9,A～Z(I,O,Q除く))"`).

So a line-oriented read of the index is wrong in three specific ways, all silent:

- **Counting records by counting lines over-counts.** The 工程管理 index has 3,288 records on 3,294
  data lines. (Confirmed the hard way: the discrepancy looked like a builder bug and cost a round of
  debugging.)
- **`$_ -split ','` splits inside quotes**, so the `name` field comes back truncated for the record
  above.
- **A continuation line matches no id and does not start with `#`**, so a naive filter drops it and
  leaves the record's first line with an unterminated quote — a malformed CSV handed to an agent.

Grep/`Select-String` for a single id is fine (an id never contains a newline, and it is the first
field). Anything that walks records must track quote state — see the subsetting snippet in
`reference-index.md`.

## Folders to always exclude from project-wide searches

When any skill searches broadly across the whole `Unicorn` project root (Glob/Grep for a table ID,
a design-doc filename, a DB layout file, etc.), always exclude these path patterns up front —
each confirmed out of scope by the user directly. A file found only under one of these should never
be treated as a real hit (e.g. a table's layout "found" only in `90_Branches/` is not the same as it
being found in the real WG folder structure).

**Quick reference — exclude these from every recursive search's scope:**

- `jira_slack_notifier/**`
- `90_Branches/**`
- `01_Doc/04_共通設計/90_JAGUR各管理台帳/**`
- `*_*WG/開発DDL作成用*/**` (any WG, any date suffix)
- `**/11_単体テスト/**/サンプルデータ/**`
- `**/11_単体テスト/**/参考データ/**`

**Why** (background, skip on a routine run):

- `jira_slack_notifier/` — unrelated internal tooling repo, not a design-doc/DB-layout folder.
- `90_Branches/` — personal/WIP branch copies, not authoritative.
- `01_Doc/04_共通設計/90_JAGUR各管理台帳/` — superseded pre-migration ledger copies.
  `.claude/settings.json` denies `Read` here, but Glob/Grep and the Excel-COM dump script (opens by
  raw path, bypassing the `Read` deny) still see these files — exclude explicitly regardless.
- `<WG>WG\開発DDL作成用<date>\` — always excluded; a former exception for cross-WG table-layout
  lookup no longer applies.
- `.../11_単体テスト/.../サンプルデータ/` and `.../参考データ/` — test-data files whose names match
  real table IDs (e.g. `JAGUR.TXJAM008.csv`); confirmed never real evidence across multiple reviews.

## Don't parallelize a large table/sheet list across your own sub-agents

However large the list (e.g. `PSJCO308_焼成ｻﾔ詰め組み.xlsx`'s 29 更新条件表 sheets, or its 2092-row
画面設計書), work through it yourself, sequentially — do not fan out to your own sub-agents to split
it. Confirmed real failure on `PSJCO308`: both `design-doc-io-table-check` and `xlsx-db-column-check`
split their 29 tables across 4-7 sub-agents each; several got broken/empty prompts and returned
nothing, others were still running when the parent's own turn ended (forcing the orchestrating
session to step in and force a synthesis), and the extra request volume materially contributed to
the session hitting its rate limit. None of it was faster or more thorough than working the list
directly — it only added failure points and cost.

If a list is too large for one pass, work it in batches within your own turn (e.g. 5-10 tables at a
time, repeat) and report any remaining gap explicitly as a coverage limitation — don't silently drop
scope, and don't spin up sub-agents to cover the rest. Only the orchestrating session decides whether
to split a REV across multiple parallel agents.

## Excluding struck-through / grayed-out rows from review

**This is already done for you. Do not run your own strikethrough or gray-out scan.** The dump
script resolves both while the workbook is open: fully-struck and gray cells are absent from the
`.txt`, and partially-struck cells carry only their live text. A row you can see in the dump is
live; a row that was struck simply is not there. Re-deriving this per agent was the single largest
source of duplicated cost (~49k tokens × 5-6 agents) **and** of false findings — see "What this
prevents" below.

Read this section to understand what the dump has already decided on your behalf, and when to reach
for `_DELETED_DIGEST.txt`.

### Why the content is excluded at all

Design docs are often copied from an older workbook and edited in place. This project's writing-rule
checklist (`01_Doc/99.共通資料/設計書記述ルール/05.設計書記述ルール_チェックリスト.xlsx`, sheet
"ﾁｪｯｸﾘｽﾄ", item 1-5) says authors should delete struck-through rows entirely and turn red
"to-be-fixed" text back to black when reusing a workbook this way — but that cleanup is often
skipped, leaving struck-through/grayed rows still physically present. **Content marked this way is
inactive/deleted-in-spirit and must never be treated as something the program actually
references** — don't count it toward a "referenced columns" list, don't flag it as a
naming/consistency violation, don't cite it as evidence of what the current design does. Note that
red alone does *not* mean deleted (red is the "to-be-fixed" marker and is still live); only
strikethrough and gray are.

A one-line "N struck-through/grayed cells excluded at dump time" note in the final report is enough —
never enumerate them as findings. The per-sheet `dead=`/`partial=` counts the dump script prints are
exactly that number (a gray cell with no visible text still counts; that is harmless).

**An empty or near-empty live dump for a sheet is meaningful, not a dump failure.** When an entire
更新条件表/画面設計書 sheet comes back struck top to bottom — including its own header — the correct
read is that the **whole sheet is superseded** (commonly: an old JAGUR-era 更新条件表(<TableID>)
sheet that a newer 更新条件表(<TableID>WF) sheet has replaced). Exclude the whole thing from the
review and say so. Per explicit user direction, red+strikethrough always means "exclude from REV
scope" in this project, with no exception for how broadly it is applied — do not reason your way out
of it ("this can't be meaningful, it's on every row including the header, must be leftover noise").
That reasoning has been tried and explicitly overruled.

### When to read `_DELETED_DIGEST.txt`

**A digest with no entries means nothing on those sheets was struck or gray** (the COM digest is then
0 bytes; `live_dump.py`'s still has its two `#` header lines). **Its line format depends on who
produced it**: the COM dump's grouped blocks (next paragraph, bare numbers omitted as filler) or
`live_dump.py`'s one record per cell (`<sheet> [r,c] DEL|GRAY|PART:
value`, numbers kept — a value may contain newlines, so a record can span lines: parse by the
`<sheet> [r,c]` prefix, not line by line). With `--prefix` the digest is `_DELETED_DIGEST_<prefix>.txt`. A row that *looks* deleted in the digest may have been moved — confirm against
the live dump before calling something removed. Never rely on a struck *number* being
listed: to decide whether a gap in a numbered list was left by a deleted row (which writing-rules W2 reports —
the rows after it must be renumbered), look for **any deleted content on the rows between** the two live numbers.

**COM digest only:** it holds what was removed, grouped into contiguous row blocks, with `DEL` (whole cell),
`GRAY` (whole cell, gray) and `PART` (`raw=` vs `live=` for a partially-struck cell) entries. Only
structural filler is left out — a bare row/condition number, a hyphen placeholder, a comparison
operator — and each block still reports how many it dropped (`+ N filler cells omitted`). Short but
meaningful cells are listed in full: `(5)`, `※2`, an alias `Y`, `引数`, `ﾗﾝｸ` and the like all
survive the filter, because deletion asymmetries usually hang on exactly those.

Most checks never need it — they are asking "is what the doc *currently* says correct?", and the live
dump answers that directly. Reach for the digest only when a finding turns on **what was deleted**,
which in practice is `design-doc-internal-consistency`:

- A section whose counterpart was deleted while it stayed live — e.g. a ※-note whose only reference
  was removed, or a "(通常/識別ｶｰﾄﾞ)" wording left behind after the 識別ｶｰﾄﾞ output rows were deleted.
  The live dump shows the survivor; only the digest shows that its partner is gone.
- A step-number or branch table with a hole in it, where the missing branch was struck rather than
  renumbered.
- A "削除" revision note sitting next to content that is *not* struck — a real and load-bearing
  ambiguity (confirmed on `SXJCB147`'s `帳票設計書(RXJC042)` 検索条件 No.5, where the surrounding
  same-day deletions *were* struck and this one was not).

If you are about to report a section as "a leftover that should have been deleted but wasn't cleaned
up," check the digest first — it may already be marked dead, in which case there is nothing to fix.
Confirmed for real on `XJC_ｼｽﾃﾑ共通設計書.xlsx`, sheet `ﾛｯﾄ停止ﾁｪｯｸ`, rows 829-832 (a
"結合条件(A INNER JOIN B)" block left over after its alias B was reassigned from a real table to a
delegated get-item sub-block): a review reported this as a live, not-yet-cleaned-up defect, but every
cell in the block was `Font.Strikethrough=True` — it had already been correctly deleted, and the
"defect" was a pure false positive.

### What this prevents

Every one of these was a real false finding produced by an agent doing its own scan, or skipping it:

- **Six tables reported as "used but not declared in the I/O table"** (PXJCO193), entirely because
  the scan was skipped on a 1000+ row sheet whose 参照ｴﾝﾃｨﾃｨ blocks were red-and-struck-through 100+
  rows deep. Sheet size was exactly why the scan mattered most, and exactly why it got shortcut.
- **`帳票設計書(RSJC035)`'s `注意事項備考` reported as a column that doesn't exist in `TXJCM137`**
  (`SXJCB147`, cells `F202`/`Q202`): raw text was `注意事項備考` / `A.注意事項備考`, but only
  `注意事項` was live. TXJCM137 has `備考` and `注意事項` as separate columns — the doc was correctly
  referencing the latter with a stale, not-fully-deleted `備考` glued on.
- **`COUNT(A.層数層No)` reported as referencing a nonexistent column** and "fixed" to
  `COUNT(A.層No)` (`PXJCO124_ﾛｯﾄ振向け.xlsx`, `ﾁｪｯｸ処理設計書(GXJC124A)`, `[280,17]`) — `層No` was
  already the live text; `層数` was the struck leftover. The doc was already correct.
- **`"GSXJC205A"` reported as a typo of the screen ID `GSJC205A`** (`PSJCO205_返品処置指示発行.xlsx`,
  `画面設計書(GSJC205A)`, `[333,28]`) — only the `X` was struck; live text was an exact match.
- **`③④` treated as two live entity references** (`PSJCO205`, `更新条件表(TXJCM006)`, rows 74/84/95,
  col 16 取得元) when only `④` was live — the sheet's own row-9 legend documents the renumbering that
  stranded `③`.

The last four share one shape: a **mixed-formatting cell**, where `Font.Strikethrough` returns
`System.DBNull` rather than `True`/`False`. That is why the dump script drops to per-character
reconstruction on exactly those cells. The trap is that `System.DBNull` interpolates into a
PowerShell string as an *empty string* — `Write-Output "strike=$whole"` prints `strike=` whether the
value is `False` or `DBNull` — so an ad-hoc scan can read "mixed" as "not struck, live" and never
notice. Test the type explicitly (`-is [System.DBNull]`) and never eyeball a printed value. The dump
script does this; a hand-rolled scan usually doesn't.

### One judgment call the dump can't make for you

**Parallel `処理区分="..."の場合` (or similarly-named) branch variants inside one sheet.** A common
shape in this project's 画面設計書 is two or more parallel sub-blocks handling different values of the
same discriminator (e.g. `品目コード` vs `管理No`, one per branch), often followed by several more
sub-blocks that logically belong to just one of those branches. When one branch is deprecated, the
strikethrough frequently covers not just that one block but every subsequent block that depended on
it too, spanning hundreds of rows and several numbered sub-sections in a row.

In the live dump this appears as a *gap* — a discriminator with no handling. Whether that gap is a
correct deprecation or a genuine design hole is the finding, and it needs the digest plus your own
reading of the surrounding branch structure. `SXJCB147`'s 部門GRP="SC200"(SMD) row, left with no
帳票 after RSJC034/RSJC036 were deleted, is the canonical example of the "genuine hole" case.

## Parsing a dump line

**A logical row is NOT always one physical line.** Cell values in these workbooks routinely contain
newlines — a 属性 cell reading `TextBox⏎※5`, a 初期値 cell reading `新規:空白⏎ｺﾋﾟｰ登録・解除:…` — and
the dump writes the value verbatim, so the rest of that row's `[row,col]=value` tokens continue on
the next physical line(s). Reading the file with `ReadAllLines`/`Get-Content` and treating each line
as a row therefore **silently loses every token after the first embedded newline**.

Confirmed for real, and it produced a wrong conclusion before it was understood: on
`PXJCO128_ﾛｯﾄ停止指示登録.xlsx`'s `画面設計書(GXJC128B)`, row 509's 属性 cell is `TextBox⏎※5`, so the
physical line ends at `[509,18]=TextBox` and `[509,22]`, `[509,24]=30`, `[509,31]`, `[509,34]`,
`[509,36]` all sit on the following line. A line-oriented check read the row as having an empty 桁数,
concluded a real finding was a hallucination, and was only corrected by reading the cell back through
Excel COM. On that one sheet this affects most of the `Ⅴ．画面項目定義` rows.

**So group tokens by the row number inside each `[r,c]=` token, never by physical line.** Scan the
whole file for `\[(\d+),(\d+)\]=` matches and bucket them by `r`; a token's value runs from after its
`]=` up to the next `" | "` or the next `[r,c]=` token, whichever comes first. A quick
`Select-String`/grep for one coordinate is still fine — it is only row-at-a-time reading that breaks.

Within a physical line, split on the literal `" | "` first, then take everything after `]=`
**verbatim** — do not trim the value. Cell values in these workbooks routinely carry significant leading or trailing
spaces (150 of the 980 non-empty cells on `PXJCO192_処置指示登録.xlsx`'s `ﾛｯﾄ管理C　処置指示登録`
sheet alone, including cells that are a single space used as a spacer), which makes a regex like
`\[(\d+),(\d+)\]=([^|]*)` plus a trim silently corrupt them. Verified: parsing verbatim reproduces
all 980 cells of that sheet exactly; the trimming version reported 149 false differences.

**Before concluding a section or ID is missing, check the dump's cap.** The COM dump caps at 20000
rows / 260 columns and prints `TRUNCATED` when it cuts (`live_dump.py` has no cap unless `--max-col` was given); compare the `rows x cols`
the dump printed for the sheet against that. A sheet larger than the cap needs a targeted re-dump,
not a "not found" finding.

**Large dumps exceed one Read.** A big 画面設計書 dump (~70 KB+) is over the Read tool's limit — page it
with `offset`/`limit`, or pull the rows you need with `dump_cells.py <dump> <row> [row2]`.
**On Windows PowerShell 5.1, `Set-Content -Encoding utf8` / `Out-File` write a BOM**; a list file fed
to python then starts with `\ufeff`. Write such files from python, or read them with `utf-8-sig`.

## Program structure variants to expect

Every REV skill's procedure is written assuming the "default" shape — one プログラムID, one 画面ID,
one 画面設計書 sheet. Two real variants recur often enough in this project that they're worth
checking for up front, before assuming a section is simply missing or that a skill's default
evidence-source doesn't apply:

**A program can have NO 画面設計書 sheet at all** — this happens for a pure batch program (プログラムID
ends in `B`, e.g. `PXJCB102`, `PXJCB134`) or a report-only サブプロ (`S`-prefixed, e.g. `SXJCB147`).
Confirm this from 表紙's "Ⅱ．設計書構成" list (画面設計書 row marked `-`/`-`) before concluding
anything about screen-item checks doesn't apply. When there's no 画面設計書, the column-level
get-item evidence (参照ｴﾝﾃｨﾃｨ blocks, 取得項目/検索条件/結合条件) that a screen program would carry
in 画面設計書's "Ⅲ．画面表示仕様" instead lives in one of two places, and both need checking:
- **機能定義書's own "Ⅳ．機能処理概要"** — a pure batch program (no 帳票設計書 either, e.g.
  `PXJCB102`, `PXJCB134`) writes its 参照ｴﾝﾃｨﾃｨ blocks directly inline in this narrative section,
  numbered as sub-steps (e.g. "(2).共通ｺｰﾄﾞﾏｽﾀより完了予定日に加算する月数を取得する。" followed by
  its own 参照ｴﾝﾃｨﾃｨ/取得項目/検索条件 block).
- **Each 帳票設計書(<ReportID>) sheet's own get-item blocks** — a report-generating サブプロ
  (`SXJCB147` is the confirmed example) delegates almost all of its actual table access to its
  帳票設計書 sheets' own "Ⅲ．編集仕様" sections, each with the same 参照ｴﾝﾃｨﾃｨ/取得項目/検索条件/
  結合条件/ｿｰﾄ順 shape as a screen's get-item block — 機能定義書 itself may carry only one or two
  such blocks (or none) and just says "帳票設計書通りとする。" for the rest. Don't stop at "this
  program's 機能定義書 barely references any tables" — check every 帳票設計書 sheet too before
  concluding a declared table is unused, or that a table used in a report isn't declared.

**A single プログラムID can pair with MORE than one 画面ID** — confirmed for real on
`PSJCO304_着手ﾒｯｾｰｼﾞﾒﾝﾃﾅﾝｽ.xlsx`: one プログラムID (`PSJCO304`) pairs with two screens, `GSJC304A`
and `GSJC304B`, each with its own `画面設計書(GSJC304A)`/`画面設計書(GSJC304B)` sheet and its own
`ﾁｪｯｸ処理設計書(GSJC304A)`/`ﾁｪｯｸ処理設計書(GSJC304B)` sheet — while sharing a single set of
更新条件表 sheets and a single Ⅲ．入出力定義 table in one 機能定義書 sheet. Confirm the actual sheet
list before assuming "one 画面設計書" — if there's more than one, run every per-screen check (event↔
processing-overview, screen-item ID dictionary, message ID, three-way match, item-order consistency,
DB-column extraction) **separately for each screen**, and when verifying I/O-table usage, search
*all* screens' get-item blocks (not just the first one you find) before calling a table "unused."
Also expect a `ﾌｧｲﾙ出力仕様書(<FileID>)` sheet to show up alongside multi-screen programs like this —
treat its own get-item blocks (if any) the same way as a 帳票設計書's, per the batch-program note
above.

## 区分名称/区分コード lookups — always use the STEP2 file directly, and match the group name exactly

A design doc's ※-note frequently delegates a code→label lookup to `ｼｽﾃﾑ共通設計書.区分名称`,
naming a specific group (e.g. "区分名称 ﾛｯﾄ停止区分(ﾛｯﾄ停止指示登録) を参照"). **Always go straight
to `01_Doc/04_共通設計/09.区分名称_step2.xlsx`, sheet `区分名称_STEP2～`, as ground truth** — per
explicit user direction, this is a standing rule, not a per-run judgment call. Do not open the
unsuffixed `01_Doc/04_共通設計/09.区分名称.xlsx` at all (it's a superseded older version), and don't
probe the folder for some other/higher `_stepN` variant each time — STEP2 is the one to use, always.

**Independently of file version, a single 区分名称 file can carry more than one group with very
similar names — an old group and its renamed/expanded replacement coexisting side by side** — so a
keyword search alone (e.g. searching for "ﾛｯﾄ停止区分") can silently match the wrong one. Confirmed
for real: `09.区分名称_step2.xlsx`'s "区分名称_STEP2～" sheet contained BOTH a plain **`ﾛｯﾄ停止区分`**
group (row 846 — fully struck as of 2026-10-06, so the live index no longer has it; an old code scheme: `4`=ﾃｰﾌﾟﾛｯﾄNo, `5`=波及範囲検索, `6`=製造ﾛｯﾄNo, no `C`/`D`) AND a
separately-named **`ﾛｯﾄ停止区分(ﾛｯﾄ停止指示登録)`** group (row 2249, the current scheme actually used
by `XJC_ｼｽﾃﾑ共通設計書.xlsx`'s `ﾛｯﾄ停止ﾁｪｯｸ` sheet: `4`=品目ｺｰﾄﾞ+ﾃｰﾌﾟﾛｯﾄNo, `5`=製造ﾛｯﾄNo,
`6`=品目ｺｰﾄﾞ+製造ﾛｯﾄNo(部分一致), through `C`/`D`). A review that matched on the shorter/plainer name
without checking the design doc's own ※-note for the EXACT full group name in parentheses reported a
"stale master, codes don't match" defect that was entirely a wrong-lookup false positive — the
correctly-named group matched the live design doc's codes perfectly. Always copy the group name
verbatim from the design doc's own delegation note (including any parenthesized qualifier) and match
it exactly against the 区分名称 sheet's group-header cells, rather than fuzzy/keyword-matching the
first similarly-named group found.

## Seeing the actual screen layout (画面設計書 Ⅰ.画面ﾚｲｱｳﾄ)

The `Ⅰ.画面ﾚｲｱｳﾄ` section's cells are **empty in every dump** — the layout is a floating picture, not
cell content, so a text dump can never show it. When a check needs the visual layout (item placement,
which group frame an item sits in, whether a control is drawn at all), get the picture instead:

- **Do not** try `Range.CopyPicture` + `ChartObjects().Add` + `Chart.Paste` + `Chart.Export`. It runs
  without error against an invisible Excel instance but writes ~200-byte blank PNGs, because the
  clipboard round-trip does not work headless. (`$ws.ChartObjects` also needs the parenthesised
  `$ws.ChartObjects()` form in PowerShell, or `.Add` reports "does not contain a method named 'Add'".)
- **Do** unzip the workbook and read `xl/media/` directly — no Excel at all:
  `[System.IO.Compression.ZipFile]::OpenRead($xlsx)`, then extract entries under `xl/media/`.
  The layouts are usually `.emf` (vector); convert each with
  `System.Drawing.Imaging.Metafile` → `Bitmap` → `Save(...,ImageFormat::Png)` at ~1.6x scale, then
  Read the PNG. `_shared/scripts/extract_images.py <workbook> <out_dir>` does all of this (sheet
  mapping, EMF rendering, icons and duplicates marked) and writes `index.tsv`. **Which pictures are
  current is decided by where they sit, not by their format:** a `.png` pasted on a `画面ｲﾒｰｼﾞ*` sheet is
  usually a screenshot of the *old* (JAGUR-era) screen, often with review annotations — history (the
  sheet's **cells**, by contrast, are the current screen drawing — check 14); but a `.png`
  pasted on a 機能定義書/画面設計書/ﾁｪｯｸ処理設計書/更新条件表/ﾌｧｲﾙ出力仕様書 sheet is usually live design
  content (`PXJCO152` `ﾁｪｯｸ処理設計書(GXJC152A)` `[471,4]` ランクチェック表) and is compared with the text
  by `design-doc-internal-consistency` check 13. Only a picture of the old system's spec pasted beside
  the form as reference (JAGUR IDs such as `FMPAP10`, `GXAB013`) is history there too.
- Map picture → sheet by listing `$ws.Shapes` per sheet (`Type=13` is a picture) and comparing
  `Top`/`Width`/`Height` against the media entries' sizes; a 画面設計書 sheet typically holds one
  picture for the main screen plus one per 明細の続き strip.

`pdftoppm` is not installed, so exporting a sheet to PDF and reading its pages does not work either.

## Workbook template notes

- Read the sheets of `read/` with the Read tool (not `cat`/Bash) — the `[row] col=value`
  format is compact enough to scan quickly and lets you cite exact cells back to the user.
- Table/column-layout workbooks in `07_データベース・ファイル設計書(仮)`-style folders follow a
  fixed template: a **"ﾃｰﾌﾞﾙﾚｲｱｳﾄ"** sheet with the table ID/name at row 6
  (`[6,1]=<TableID>` / `[6,6]=<Table name>`), header at row 7
  (`No. | 項目名 | 項目ID | 属性 | 桁数 | DB桁 | I01... | notnull | 備考`), and one data row per
  column from row 8 onward — `[r,3]` is the Japanese column name (項目名), `[r,12]` the physical
  column id, `[r,19]`/`[r,23]` the DB type/length.
- Program/screen design workbooks (機能定義書系) follow a fixed sheet set: 表紙 → 機能定義書 →
  画面設計書 → 詳細設計書 / ﾁｪｯｸ処理設計書 → 更新条件表(<TableID>) — section headers use Roman
  numerals (Ⅰ．Ⅱ．Ⅲ...) which are stable anchors to grep/read for across programs.
