---
name: rev-followup-check
description: Confirm the designers' answers on a returned REV指摘一覧 (対応結果 filled in — usually `<ID>_REV指摘一覧_<date>_ｺﾍﾞﾙｺ編集.xlsx`) against the revised design-doc workbook, and find what the revision broke. Gets the base version (the SVN revision the findings were raised on) and the current one, diffs them row-aligned with `_shared/scripts/xlsx_diff.py`, gives every finding a verdict (OK / 一部対応 / 未対応 / 対応不要を了承 / 回答の根拠誤り / 撤回), traces every change across all sheets (renamed or renumbered names, ※n and (n) references and whether their target works where it is used, copies, the cross-sheet comparisons of each changed sheet redone whole, conditions/SQL including unique-key duplicates and checks against rows the same event deletes, partner files changed since the base), runs the machine checks against the base version, and writes the next REV指摘一覧 with only the open items. Use when the user hands back an answered findings list and asks 対応結果確認 / 残課題がないか確認 / 修正確認 / 再チェック / 回答確認 — not for a first or full REV, which is `rev-program-review`.
---

# rev-followup-check

A follow-up REV is not a smaller full REV. It starts from the previous findings and from the changes
the designers made, and widens only as far as those changes reach. It exists to catch three things:

- **(a) a wrong fix** — the answer says 修正済, the cell changed, but the new text is wrong (condition
  inverted, another column, a fix different from the suggestion that changes the meaning, a new typo);
- **(b) a partial fix** — one of several cited cells fixed, one copy of a duplicated block fixed;
- **(c) a fix that broke an unchanged place** — the new text contradicts, or depends on, something
  the designers did not touch.

It does **not** look for old problems unrelated to the changes — say so in the report and in the
list's A2, and offer a full REV (`rev-program-review`) when the user wants one.

This procedure was ported from my-review-skills' 再チェック (2026-12-07) after a hand-made follow-up
of PSJCO301 marked a fix OK that my-review's procedure showed to be unworkable (step 3, the ※2 case).

## Inputs

- **The returned list** (the path the user gives, or the newest `*_ｺﾍﾞﾙｺ編集.xlsx` / answered list of the
  program's series). Dump it with openpyxl to a UTF-8 text file — print to a file, not the console
  (cp932 consoles raise UnicodeEncodeError on these sheets). Its A2 names the target workbook and the
  **base revision** (`…（SVN r85267）`); columns I-L carry 対応要否 / 対応結果 / 対応者 / 対応日.
- **The target workbook** in the SVN working copy, and its **current committed revision**:
  `SubWCRev "<xlsx>"` (prints `Last committed at revision N`) — N is the version the answers describe.
  The SVN update hook may move the working copy past it during the run, so get N by `cat` like the base
  (step 1) rather than copying the working file.
- **The series' earlier lists** (same folder; the rounds before the returned one). Answers 対応不要 /
  保留 there are settled: a finding of the same substance is not raised again, and a suggestion the
  designers adopted as written is not reopened. Read their **A2** too: a point we withdrew there (「チーム
  慣例のため撤回」) or said we would not raise again stays withdrawn — `PSJCB301` 1-1 (2026-12-03) re-raised
  TXJZM003 in Ⅲ, which three earlier lists' A2 had withdrawn (11 of 15 books leave it undeclared).
- **A base per file.** A2 may give another revision for a partner (a ledger checked at r85339 while the
  book is at r85368); use each file's own base.
- **A later list.** When the series' folder already holds a list newer than the returned one (its own
  follow-up, or an answered copy of it), tell the user before starting — this round may already be done.

If A2 has no revision, use the REV date: `/revision:{YYYY-MM-DD}` gives the state at 0:00 of that day
(for a REV of the "11/17 update", pass the REV day). If neither is known, ask.

## Step 1 — Get both versions

There is no `svn` CLI on this machine — only TortoiseSVN. This runs unattended:

```
"C:\Program Files\TortoiseSVN\bin\TortoiseProc.exe" /command:cat /path:"<xlsx>" /savepath:"<scratch>\old_r<base>.xlsx" /revision:<base> /closeonend:2
```

It returns before the file is written: wait until `old_r<base>.xlsx` exists and its size is stable.
Get the current one the same way (`/revision:<cur>` → `new_r<cur>.xlsx`). A file that did not exist at
that revision makes `cat` fail silently (exit -1, no file written): that is how a partner new since the
base shows — a PH3 ﾃｰﾌﾞﾙﾚｲｱｳﾄ created after the base switches the layout precedence from PH2 to PH3
(`PSJCB301` TXJCM008, PH3 created r85450). Never open either with a tool that saves, and never write to
the working copy or SVN. Run Python with `PYTHONIOENCODING=utf-8` and write logs to files: piped
through PowerShell, sheet names come out garbled.

Dump the **new** version (`_shared/scripts/live_dump.py <new> <out> --hidden`) and read its sheets from the reading copy
(`dump_cells.py --read <out> <read>`, which also prints the line ranges to read; `agent-guide.md`). Dump the old one too when a sheet's change is large. In a live dump a
line that does not start with `[r,c]=` continues the previous cell (cells hold line breaks): join it
to the previous record before comparing — a parser that reads only `[r,c]=` lines misses text added
on a cell's second line (PSJCO307 ﾁｪｯｸ No.37, 2026-12-03).

## Step 2 — Diff

```
python _shared/scripts/xlsx_diff.py <old_r<base>.xlsx> <new_r<cur>.xlsx> <scratch>\diff.txt
```

Rows are aligned by content, so an inserted row does not turn the rest of the sheet into changes;
`[-text-]` is struck or gray (deleted) text, `{FF0000|text}` red (revised) text, `merge-`/`merge+` are
merges whose shape changed (merges that only moved with their rows, or came with a `+`/`-` row, are
counted, not listed; `merge± … region re-laid out` / `… blank-area layout` lines summarise many at once —
open the sheet there only if the row diffs of that region need it). A 更新条件表's 取得条件 panel (BB-CZ)
is its own section `[取得条件 BB-CZ]`, aligned apart from the update table beside it (without that, one
changed cell of `PSJCB301` TXJCA317 showed as 42 rows and 105 merges). `shape-`/`shape+` lines are text
boxes and flowchart shapes whose text changed (`PSJCB301` 2-6 struck a flowchart branch — invisible to a
cell diff). For a ledger pass `--skip-formulas` (TODAY() columns: `04.ﾒｯｾｰｼﾞ管理` 626 s / 7,705 lines →
1.3 s / 18 lines), and `--grep "<ID>|<ID>"` to keep only the program's IDs or `--ignore-cols` for a generated
column (`82.画面項目辞書`'s SQL column). **A `- r` row with no strike before it** is a deletion the
project's own convention (delete by striking) would not produce: check whether a finding asked for it —
`PSJCO306` (2026-12-04) dropped 移動先排他ﾌﾗｸﾞ from GSJC306B's ﾊﾟﾗﾒｰﾀ/Ⅴ/Ⅵ (`- r60/r175/r215`) and from
GSJC306A `X565` with no strike, red, memo or history, undoing the 9/25 fix of a 高 finding. Read **the
whole file**. Sort every change into:

- a change that answers a finding (most carry a margin memo `2026/12/4 ｺﾍﾞﾙｺKK 変更` at col ≥ DA);
- **指摘以外の変更** — changes no finding asked for (other tickets, NCRN fixes, layout shifts). They are
  in scope for step 4: a change is a change, whoever asked for it;
- noise: header dates and names (作成日/更新日/作成者/更新者), 表紙 改訂履歴 rows, margin memos themselves, and any change
  on a sheet whose name contains 参考 (out of scope, `_shared/agent-guide.md`).

**Split the work** when the diff is large — 100 diff lines or more, or 3 or more sheets changed other
than 表紙/headers (count neither `merge` lines nor sheets whose only change is the header date): one **判定** agent for step 3 and one **影響範囲** agent per group of changed sheets
for step 4 (for example ﾁｪｯｸ処理設計書＋更新条件表 / 機能定義書＋ﾌｧｲﾙ入出力 / 画面設計書＋画面ｲﾒｰｼﾞ). Give
each the diff path, both dump folders, the returned list's dump, the earlier lists, the step it owns
and the sections of the check skills it applies (listed in step 4); none sees another's result. A
small diff the orchestrator does alone.

## Step 3 — A verdict for every finding

Read every finding of the returned list against the current text of **every** cell it cites and
every comparison cell. One verdict each:

| verdict | when |
|---|---|
| **OK** | Fixed as intended, re-read against the original finding's own viewpoint. "The old text is gone" is not enough: check the new wording for a new error (inverted condition, the wrong column, a different fix that changes the meaning, a typo) — if there is one, the verdict is 一部対応 and the error is also a new finding. |
| **一部対応** | Some of the cited cells or copies fixed; name the cells still open. Also: fixed, but the fix creates a problem (raise it as a new finding with 備考「前回x-yの修正で発生」). |
| **未対応** | Answered 修正済 (or not answered) but nothing changed in the cited cells — say which answer and which cells. |
| **対応不要を了承** | Answered 対応不要/保留 with a reason that checks out — "PXJCO161 も同じ書き方" (verify it is), "仕様どおり" (verify against the 要件/共通設計). Not raised again; one line in A2. |
| **回答の根拠誤り** | The reason given is factually wrong — verify each claim: "ルールがない" while `XXXXX000_ｾﾙﾌﾁｪｯｸ用` D55 says otherwise; "他機能も書いていない" while 30 of 40 books do (PSJCO307 5-3/6-1, 2026-12-04). Re-raise with the evidence (sheet, cell, count) — **unless the document is fixed anyway**: then OK, noting 「回答の根拠は誤り（…で修正済み）」 (`PSJCB301` 2-5/7-1: answered 「取消線が青なので認識されていない」, but the base had no strike — another designer struck it on 12/4, 表紙 blue history). |
| **撤回** | Our finding was wrong — its substance, not only its 想定修正 — or a rule changed since, or it re-raised a point an earlier list withdrew: give the reason and the source. When the designers answered 対応不要 to such a finding, say 撤回 (not 了承): the error was ours. |

**Verify an answer that leans on other books.** 「他機能も書いていない」 — count the population (`PSJCO306`
5-2: 31 of the 40 TXJAM100 sheets write ※DELETE→INSERT, `PSJCO307`/`308` among them). 「PXJCO161 に合わせた」 —
find the partner's block for the same event and table and compare that, not the first similar line
(`PSJCO306` 3-2: our own list had cited PXJCO161 TXJCM006 `R326`; the matching block's `R155` reads like this
program, so the answer stands — and the correction of our citation goes first). A wrong basis on a 低,
cosmetic finding whose real reason is the size of the fix (「(1-N)のﾙｰﾙは無い」 against ｾﾙﾌﾁｪｯｸ D55, PSJCO306
8-1): re-raising is the default; accepting it as a deferral is the reviewer's call — say which in A2,
with the rule the answer missed (on 2026-12-04 the reviewer accepted 8-1 that way).

**Check what a fix points to, not only that it points somewhere.** A fix that adds a reference — a
`※n` note, `【…参照】`, `(n)`, a 共通ｺｰﾄﾞﾏｽﾀ lookup — is OK only when the referenced block's inputs
exist where the fix uses it. PSJCO301 (2026-12-07): 4-1 asked for `"*"` on 勤務帯ｼﾌﾄ in the template's
header when it is required; the fix added `※2.勤務帯必須ﾁｪｯｸｴﾗｰﾚﾍﾞﾙ="2"の場合"*"を付加…【ﾁｪｯｸ処理設計書.Ⅱ.(3)参照】`.
The follow-up marked it OK because (3) exists and is the right block — but (3) is keyed on
`X.工程ｺｰﾄﾞの先頭5桁` / `X.作業場ｺｰﾄﾞ` with X = the imported file, and the template is written before
any file exists (`0件出力 あり ※ﾃﾝﾌﾟﾚｰﾄﾌｧｲﾙのためﾃﾞｰﾀ部の出力なし`), so the key cannot be built.
The general rule is `design-doc-internal-consistency` check 25.

**When our own finding or suggestion was the problem, say so first.** If the designers implemented the
list's 想定修正 as written and it does not work, the verdict is 一部対応, the new finding's 備考 says
「前回の想定修正（…の案）の誤り」; if the finding itself was wrong, the verdict is 撤回. Either correction
opens A2 and the chat report — the reader trusts the rest of the list only if the list owns its own
mistakes.

## Step 4 — Trace every change (finds (c))

For **every** change of step 2 — answers and unrequested changes alike — look beyond the changed cell
for whatever uses it. Apply the rules of the check skills named below; their SKILL.md is the authority.

1. **Names and numbers.** Grep the new dump of **all sheets** for each changed, renamed or deleted
   item name, 画面項目ID, table and column name, `(n)` number, `※n`, message ID, button name and
   argument name. Every user must follow: renumbered `(n)`/`※n`, a renamed item still used under the
   old name, a deleted argument or note still referenced (`design-doc-internal-consistency` check 12
   "Other in-text references", check 16d).
2. **References usable where they are used** — `design-doc-internal-consistency` check 25, for every
   reference a change added or moved.
3. **Copies.** When one copy changed (G4/G5, 振向元/振向先, 件数取得/一覧取得, 実行時/再印刷時, 本表/WF/履歴),
   compare it with the other copies (`design-doc-internal-consistency` check 16).
4. **Redo the cross-sheet comparisons of every changed sheet over the whole sheet** — not only the
   changed rows:

   | changed sheet | redo |
   |---|---|
   | 機能定義書 Ⅲ．入出力定義 | `design-doc-io-table-check` (CRUD both ways; 用途 when a fix starts reading a table for a new purpose — PSJCO301 AA46: a duplicate check added on 実績取込ﾄﾗﾝ, its 用途 not updated) |
   | 機能定義書 Ⅳ．機能処理概要 | internal checks 1 and 24 against 画面設計書 Ⅳ, ﾁｪｯｸ処理設計書 headings, 更新条件表 |
   | 画面設計書 Ⅳ/Ⅴ/Ⅵ, 画面ｲﾒｰｼﾞ | internal checks 5, 6, 9, 14, 17, 20, 21 |
   | ﾁｪｯｸ処理設計書 | internal checks 9, 17, 23, and 26 when a guard (「入力されている場合」) or an item's optionality changed; `xlsx-db-column-check` step 7 on changed SQL blocks (S13 when a 共通ｺｰﾄﾞﾏｽﾀ key changed); `update-condition-completeness` C11/C12 when a check on a table the event writes changed |
   | 更新条件表 | `update-condition-completeness` (C1-C13) for the changed sheet |
   | ﾌｧｲﾙ出力/入力仕様書 | `file-output-spec-check` (ﾍｯﾀﾞｰ⇔明細, ﾌｧｲﾙﾚｲｱｳﾄ, notes) and the 入力仕様書 ⇔ ﾁｪｯｸ required/format checks |
   | 帳票設計書 | `report-design-check` |
   | sub-program arguments / screen ﾊﾟﾗﾒｰﾀ | internal check 18 against the callers/callees |

   A batch (no 画面設計書) skips the screen rows. Redoing a whole sheet also surfaces problems present in
   both versions: those are old, out of scope as in step 5 — list them in the chat report under 「両版に
   ある既存の問題（次回フルREVで扱う）」, not in the list. To tell old from new, check the base version
   against the partner files **as they were at the base** (step 1's `cat` at the base revision).

5. **Conditions and SQL.** An added or removed condition: rows multiplied by a join, a unit narrower or
   wider than the business unit, an always-false or NULL comparison (`xlsx-db-column-check` step 7);
   a duplicate or existence check the change introduced — its unit against the table's unique key
   (`update-condition-completeness` C11) and against the rows the same event deletes before inserting
   (C12). PSJCO301 2-2 (2026-12-07): the fix defined the duplicate check against 実績取込ﾄﾗﾝ by
   会社/部門GRP/管理No/工程ｺｰﾄﾞ — that both lost the in-file duplicate check (unique key I01 then fails
   on INSERT) and catches the user's own leftover rows that the same event's DELETE would remove,
   blocking the re-import the No.2 warning was written to allow.
6. **Partner files changed since the base.** For every file the workbook is compared with — the
   ﾃｰﾌﾞﾙﾚｲｱｳﾄ of each Ⅲ table, called sub-programs' and calling screens' 機能定義書, `07.共通項目取得`,
   `04.ﾒｯｾｰｼﾞ管理`, `02.共通ｺｰﾄﾞﾏｽﾀ設定値_<WG>`, the ﾌｧｲﾙﾚｲｱｳﾄ, `XJC_ｼｽﾃﾑ共通設計書` — compare its last
   committed revision (`SubWCRev`) with the base revision. A last commit above the current revision does
   not prove a change in between (`02.共通ｺｰﾄﾞﾏｽﾀ` committed r85586, byte-identical at r85368 and
   r85477): `cat` it at both revisions and compare. Diff only what the program uses — `--sheets` for the
   layout or 機能定義書 sheets it reads (1-5 s each against 134 s whole), `--skip-formulas --grep` for
   ledgers (its message IDs, 画面項目IDs, 共通ｺｰﾄﾞ keys); in three days 11 of about 50 partners had changed
   (`PSJCO306`, 2026-12-07), almost all without effect. For a search across many books, grep the sheet XML
   inside the zip (`_shared/scripts/xlsx_zip.py` `iter_sheets()`, live text only) — the zip took 7 s on PXJCO161, `live_dump.fast_load()` about 50 s. Redo the comparison for each one that changed. Say in the report which
   changed and that they had no effect, when they had none.

## Step 5 — Machine checks: run them over the whole book, report only what is new

Run the scans on **both** versions and report a candidate only when it is new in the current one. Match
through the diff's row alignment (`~ r<old> -> r<new>`), not by coordinates (rows shift) and not by
content alone (a renumbered cell or a new history number looks "new" by content — 3 false new hits on
`PSJCB301`). Neither skill below ships a script: write a short scan from its rules.

- `design-doc-formatting-consistency` (font size / merge irregularities);
- the typo rules of `design-doc-typo-check` on the **new text of every changed cell** — fixes bring
  their own typos (PSJCO301 P55 「ｴﾗｰとならなかった(…)、」 with 場合 missing; PSJCO307 「途中入力ﾎﾞﾀﾝ」
  for 途中保存ﾎﾞﾀﾝ, 2026-12-04).

A candidate present in both versions and absent from the earlier lists is an old problem, out of a
follow-up's scope: leave it for the next full REV.

## Step 6 — Verify before reporting

Apply `rev-program-review` Step 3.5 (strikethrough, template boilerplate, hidden content) to every
finding, and read every 高 / 中 / 確定 finding's cells in the original once more yourself.

**Not findings in a follow-up** (the reviewer's standing rules):
- 改訂履歴 / 変更記録 / header dates only — a fix without red text, without a margin memo, or without
  a 表紙 history row is not listed (mention it in chat at most);
- anything of the same substance as an earlier 対応不要 / 保留 answer (cite the round and ID when you
  drop one);
- the 機能処理概要 omitting the "no error" gate before its update step — the corpus convention
  (`design-doc-internal-consistency` check 24).

## Step 7 — Report and the next list

**Chat report** (in the user's language): one table of the previous findings — ID, verdict, the cells
read, one-line reason; then the new findings with severity; the unrequested changes and their effect
(or "影響なし"); the partner files that changed; and what was not checked. Corrections of our own
earlier 想定修正 come first.

**The next list**, `<プログラムID>_REV指摘一覧_<YYYYMMDD>.xlsx`, in the series' own layout: open the
returned list and copy its layout (`rev-program-review/report-xlsx.md` has the measured spec and the
traps — 指摘ID as text, row heights by display width, render to PNG and look at it).

- Rows: the open items only — 一部対応 / 未対応 / 回答の根拠誤り findings carried over (備考
  「前回x-y再掲」 or the part still open) and the new findings (備考 「前回x-yの修正で発生」 /
  「指摘以外の変更（…）で発生」). Columns I-L empty. A carried finding keeps its ID; a new one takes the
  next free number in its category (`PSJCO306`: 2-1/2-2/2-3 existed, the new one is 2-4).
- A2: target path and current revision; base revision and the returned list's name; what was done
  (「前回指摘への回答の対応確認と、修正に伴う追加課題の確認（フルREVではない）」); verdict counts with
  their IDs; the corrections of our own findings and suggestions; the unrequested changes; the partner
  files that changed and their effect; the REV date; 「次回は r<cur> を基準に差分を取る」; 「ｾﾙ位置はA1形式
  (列記号+行番号)表記」.
- Nothing open: no list — say so plainly, with the verdict table, and let the user decide.
- **Where**: beside the returned list, in the series' folder. When that is a shared folder, writing
  there publishes the list: do it when the user asked for it or a standing rule of theirs says so;
  otherwise write to `Downloads` and offer. Before replacing a list you wrote earlier, check that the
  shared copy is unchanged since (hash), that no answered copy of it exists yet, and that nobody has
  it open (`~$` lock file) — if any of these fails, do not overwrite: write a new name and say why.

**The current revision becomes the next base.** Say it in the report (「次回は r85512 を基準に差分を取る」).
