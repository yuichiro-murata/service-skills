---
name: update-condition-completeness
description: Check a program's 更新条件表(<TableID>) sheets against the table's ﾃｰﾌﾞﾙﾚｲｱｳﾄ: every column present in order (C1), notnull columns set on INSERT (C2), primary keys set on INSERT and [KEY] on UPDATE/DELETE, a 洗替 DELETE keyed on less than the period its 更新条件 rewrites (C3), 共通項目 conventions (登録者/登録日時 INSERT only, 更新者/更新日時, 排他ﾌﾗｸﾞ, 更新ﾌﾟﾛｸﾞﾗﾑID) (C4), optimistic lock specified (C5), 更新条件 trigger matching a real screen event (C6), ①②… sources defined (C7), ｼｽﾃﾑ日時 format notes (C8), 更新概要「①画面(画面ID)、②ﾛｸﾞｲﾝ情報」(C9), 「※DELETE→INSERT」 noted on a delete-then-insert block (C10), rows of one event colliding on the table's unique index — import/list rows without an in-input duplicate check, two INSERTs from one source row (C11), and a duplicate/existence check that catches the rows the same event's DELETE→INSERT would clear, blocking a re-run (C12), and an UPDATE/DELETE whose [KEY] can match several rows of a table without a primary key while the block's own fetch picks one row (C13), and the key each written table's ﾃｰﾌﾞﾙﾚｲｱｳﾄ defines — a PK column left null-able, an index on 会社ｺｰﾄﾞ/部門GRP only, a duplicate check no unique index backs, a key narrower than the 旧ﾃｰﾌﾞﾙﾚｲｱｳﾄ's (C14). Asks whether the UPDATE/INSERT/DELETE spec is complete enough to code from — not whether a column exists (xlsx-db-column-check) or the table is declared (design-doc-io-table-check). Use when the user asks to check 更新条件表 completeness, NOT NULL/主キー/共通項目の設定漏れ, ｼｽﾃﾑ日時の書式注記漏れ or ユニークキーの重複. For a full REV without named checks the entry point is `rev-program-review`; run this standalone only when selected there or asked for by name.
---

# update-condition-completeness

Reviews every `更新条件表(<TableID>)` sheet in one program's design-doc workbook against the
authoritative `ﾃｰﾌﾞﾙﾚｲｱｳﾄ` of the table it updates. The question this check answers is **"could a
coder implement this INSERT/UPDATE/DELETE from the sheet alone, and would the row it writes satisfy
the table's own constraints?"** — not "does this column exist" (that is `xlsx-db-column-check`) and
not "is this table declared in the CRUD list" (that is `design-doc-io-table-check`).

This is the second-largest finding category in the project's own review history: the
第3フェーズ基本設計 指摘傾向レポート puts 更新条件表/DB at 84% of one designer's findings and 35% of
another's, behind only 処理フロー・I/O.

## Environment

**Read `_shared/agent-guide.md` first** — scope selection, environment, the live dump, folder
exclusions, reporting conventions. Read the ﾃｰﾌﾞﾙﾚｲｱｳﾄ files live with `live_dump.py` (step 2) — never
through the COM cross-session cache "Batch variant", which keeps struck text (PXJCO125's 35 layouts,
2026-10-01: `TXJCM006` `[81,40]` dead, `TXJCA317` `[23,40]`/`[34,40]` partial).

## Sheet anatomy (measured, not assumed)

Verified against all 13 `更新条件表(*)` sheets of
`01_Doc\08_機能定義書\11_工程管理\PHASE3\PXJCO192_処置指示登録.xlsx`. Confirm the shape holds on the
workbook in front of you before trusting the column numbers — the **labels** are the contract, the
column numbers are just the common case.

```
[8,2]=更新ﾃｰﾌﾞﾙ      [8,16]=TXJCM137WF:処置指示ﾏｽﾀWF      ← <TableID>:<table name>
[9,2]=更新概要        [9,16]=①画面(GXJC192A)、②ﾛｸﾞｲﾝ情報   ← defines the ①②… source symbols
[12,2]=更新条件       [12,16]=保存ﾎﾞﾀﾝ押下時 / 分岐条件      ← the trigger, often multi-line
[14,2]=No. [14,4]=項目名 [14,16]=INSERT [14,34]=UPDATE      ← the header row
[15,2]=1   [15,4]=会社ｺｰﾄﾞ [15,16]=② [15,18]=会社ｺｰﾄﾞ  [15,34]=② [15,36]=[KEY]会社ｺｰﾄﾞ
```

Rules that make the parse reliable:

- **The header row is the row with `No.` in col 2 AND `項目名` in col 4.** Do not anchor on row 14.
  Row 13 frequently carries a free-text flow note that happens to contain an operation word
  (`[13,16]=DELETE⇒INSERT`) and will be mistaken for the header by a looser rule.
- **One sheet can hold several blocks.** Half the sheets checked had two or three (e.g.
  `更新条件表(TXJCM137)` has header rows at 14, 68 and 122; `TXJAM026WF` at 14 and 164). Scan the
  whole sheet for header rows and treat each block independently — each has its own 更新ﾃｰﾌﾞﾙ,
  更新条件 and operation set. Stopping at the first block silently skips most of the specification.
- **Operation columns are read off the header row, not hardcoded.** Observed label columns: 16, 28,
  34, 40. Accept a header-row cell as an operation when it **starts with** an operation word —
  `re.match(r"^[\s　]*(?:\d+\.|【)?[\s　]*(INSERT|UPDATE|DELETE|MERGE)", text)` — and take its kinds from
  **every** operation word in it (`re.findall`). Keep the explicit full-width space `　`: Python 3's
  `\s` happens to cover U+3000, but an ASCII/`re.ASCII`/PowerShell `[ \t]` port does not, and silently
  drops `[14,16]=　INSERT` (`PXJCO125` `TXJCA205`/`TXJCA318`/`TXJCA407` — three whole blocks). **Never anchor the end of the label.** Measured on
  the raw text (struck and hidden-sheet labels included) of the 122 工程管理 PHASE1-3 workbooks
  (2026-10-01): of 1,444 header labels, an end-anchored
  `^(INSERT|…)[0-9０-９①-⑳]*$` silently dropped **98** — `UPDATE ※1`, `INSERT※1`, `DELETE　※1`,
  `INSERT① ※1`, `INSERT-1`, `INSERT_1`, `1.DELETE`, `【DELETE】※1`, `DELETE　(※1)`,
  `INSERT(新規入力の場合)`, `UPDATE(1)⏎(削除された…明細)` — each a whole block left unreviewed. The
  prefix match accepts all 1,443 real labels and rejects only a free-text note in the same row
  (`[115,74]=更新条件表(TXJCM006)のUPDATE①でｷｰにした枝番`). **Read the suffix**: a `※n` or a
  parenthetical says when the operation runs, which C3/C6 need. A column naming two operations
  (`DELETE　INSERT`, `UPDATEDELETE`, `UPDATE(存在すれば) INSERT`) gets both rule sets: C2 for its
  INSERT side and the `[KEY]` rule of C3 for its UPDATE/DELETE side — **judged on the live label**.
  Those three `PXJCO125` blocks read `DELETE　INSERT` raw, but the DELETE is struck (digest: `[14,16]
  PART`), so the live label `　INSERT` is a plain INSERT. Circled and ASCII digits both
  occur (`TXJAM026WF` `INSERT①`/`INSERT②`, `TXJAM027` `INSERT1`/`INSERT2`), and repeated plain labels
  (two bare `INSERT` columns) are real too. The start anchor matters: several sheets put an
  unrelated
  取得ﾃｰﾌﾞﾙ/検索条件 sub-block on the same rows further right (`[14,58]=ﾊﾟﾗﾒｰﾀﾏｽﾀ.ｷｰ1`,
  `[14,58]=共通ｺｰﾄﾞﾏｽﾀ.ｷｰ1`), and a "any non-empty cell to the right is an operation" rule turns
  those into phantom operations.
- **When the header row holds no operation word, read the row just below it.** Some sheets put a case label in the
  header row and the operation under it: `PSJCOB10` `更新条件表(※採番_ﾉｽﾞﾙ管理ﾏｽﾀ)` `P13` 「ﾁｪｯｸ対象のﾉｽﾞﾙNo」 / `P14`
  `UPDATE-1`, `AH13` 「割り当て解除対象のﾉｽﾞﾙNo」 / `AH14` `UPDATE-2`. Measured over the 241 PHASE3 更新条件表 sheets
  (2026-12-17): 19 header rows are like this (`PSJAO101` `TSJAM001`/`TSJAM002`, `PSJCBB03`, `PSJCOB02`, `PSJCOB09`, `PSJCOB10`,
  `SSJCB605` `TXJAM026`) and every one has its operations on the next row; read only on the header row, all 19 blocks
  went unreviewed. Keep the case label — it is the block's trigger, like a `※n` suffix.
- **Each operation is two sub-columns: the label column `c` holds the source symbol (`①`, `②`, `-`),
  and `c+2` holds the value.** Confirmed for every observed label column (16→18, 28→30, 34→36,
  40→42).
- **"Not set" means the *value* column is `-` or empty — never the source column.** A column set
  from something other than the screen/login sources legitimately reads `[17,16]=-` with
  `[17,18]=ｼｽﾃﾑ日時`. Judging by the source column alone reports every system-supplied column as a
  missing value.
- **`[KEY]` prefixes the value** and marks the column as part of the WHERE clause for
  UPDATE/DELETE (`[15,36]=[KEY]会社ｺｰﾄﾞ`). A literal in a key position is normal
  (`[28,18]=[KEY]"000"`).
- **Struck-through blocks are already gone from the dump.** The shared dump resolves strikethrough
  live, so a withdrawn 更新条件表 block simply won't be there (in `PXJCO192`,
  `更新条件表(TXJCM137)` is a visible sheet whose entire content is struck out and marked
  `2026/6/10 福浦 削除`). Do not resurrect it from `_DELETED_DIGEST.txt` to review it. A table whose
  update spec was withdrawn but which is still declared in Ⅲ．入出力定義 is a real finding — but it
  belongs to `design-doc-io-table-check`, not here.
- **Hidden sheets are in scope** (`agent-guide.md`, "Hidden sheets, rows and columns"): a hidden
  `更新条件表(…)` is reviewed like a visible one and its findings start with 【非表示】, except a sheet the
  agent guide classes as a leftover or withdrawn — one 【非表示】 要確認 line each (this check owns that line for
  更新条件表 sheets; write it even when the program has no visible 更新条件表 — and review a non-leftover hidden
  更新条件表 even then). A hidden sheet never
  stands in for a missing visible one. `PXJCO163` hides nine: four `…_削除` (leftovers), and
  `TXJCD101`/`TXJCD201`/`TXJCD301`/`TXJCM601` whose table is not in Ⅲ at all and whose `[6,2]`
  「Ⅰ．更新条件表」 is struck (withdrawn); `TXJCM004` keeps two UPDATE blocks while Ⅲ `[42,5]` gives that
  table R only (withdrawn — one line, naming the disagreement).
- **A dump record can span several physical lines.** The dump writes one line per sheet row, but a
  cell whose own value contains a newline (a multi-line 更新条件, a `※…`-annotated INSERT value)
  puts that newline straight into the file. Parse with `_shared/scripts/dump_cells.py` (`load()` groups by the
  `[r,c]=` tokens, so embedded newlines are harmless) — never line by line, or the row is truncated at the newline and every operation
  column after it reads as empty — which looks exactly like "未設定" and produces false C2/C3
  findings. Confirmed on `TXJCM137WF` row 26 (`ﾜｰｸﾌﾛｰID`), whose INSERT value carries a
  `※ｼｽﾃﾑ共通設計書…` continuation.

## Procedure

### 1. Get the workbook dump

If `rev-program-review` already dumped it, read those scratchpad files. Otherwise dump it live with `python _shared/scripts/live_dump.py <workbook> <out_dir> --hidden`
(openpyxl; same format and digest as the shared dump). Only `更新条件表(*)` sheets matter for this check, plus the
機能定義書 and 画面設計書 sheets for the trigger cross-check in step 4 C6. A table Ⅲ．入出力定義 marks
C/U/D but which has no 更新条件表 sheet at all is `design-doc-io-table-check` step 6's finding, not this
check's — there is nothing here to review.

### 2. Resolve each 更新ﾃｰﾌﾞﾙ to its layout file

The `更新ﾃｰﾌﾞﾙ` cell gives `<TableID>:<name>`. Resolve the ID to exactly one `ﾃｰﾌﾞﾙﾚｲｱｳﾄ` file using
**`xlsx-db-column-check`'s step 3 "Quick reference"** (edge cases live there). The three rules that
decide almost every case:
1. Search the top-level `<WG番号>_<WG名>WG\07_データベース・ファイル設計書(仮)` recursively (not under
   `01_Doc`); precedence PH3 > PH2 > top-level. The flat `01_Doc\07_データベース・ファイル設計書` is not used
   for a table 11_工程管理WG owns.
2. Split the filename on `_` and require the leading part(s) to equal the ID **exactly** — `*WF`,
   `_B_`/`_IN_` variants (`TXJCM007_B_…`, `TXJAM008_IN_…`) are other tables; skip them.
3. Confirm the ID in `A6` of the sheet named exactly `ﾃｰﾌﾞﾙﾚｲｱｳﾄ`; reject a file that disagrees.
4. A 更新ﾃｰﾌﾞﾙ still written `※採番:<名称>` (no ID yet — `PSJCOB10` `P8` `※採番:ﾉｽﾞﾙ管理ﾏｽﾀ`, and `PSJCBB03`/`PSJCOB02`/
   `PSJCOB09`) resolves by name: the layout file whose name after `<ID>_` is that 名称 (`TSJCM602_ﾉｽﾞﾙ管理ﾏｽﾀ.xlsx`), `_B_`/
   `_IN_` files excluded. Review the block against it and say in one line that the sheet does not carry the ID yet (the
   ID itself is `naming-standard-compliance`'s / `design-doc-io-table-check`'s finding).

Dump each one live, one out_dir per file — the same call as `xlsx-db-column-check` step 3, so a REV
running both reuses one set of dumps (the default prefix collides for `TXJCM007` vs `TXJCM007_B`):
`python _shared/scripts/live_dump.py <layout.xlsx> <out>/<TableID> --sheets "^ﾃｰﾌﾞﾙﾚｲｱｳﾄ$" --prefix <TableID>`
— anchor the regex: unanchored, it also matches `旧`/`JAG_`/`JAGUR_`/`CP2_` copies and dated snapshots
such as `ﾃｰﾌﾞﾙﾚｲｱｳﾄ_20251002時点`, which share the live sheet's `A6` (that skill's step 3 rule 2 lists
them). ~1–7 s each.

The layout sheet's header is at row 7 and the columns this check needs are:

| col | header | use |
|---|---|---|
| 1 | `No.` | column order |
| 3 | `項目名` | the name the 更新条件表 uses |
| 12 | `項目ID` | for reporting |
| 28-35 | `I01`…`I08` | index membership — the digit in the cell is that column's position within the index |
| 36 | `default` | a DB-side default, relevant to C2 |
| 38 | `notnull` | `Y` = NOT NULL |

The positions from 28 on are the common case, not a rule: **find `I01`…`Inn`, `default` and `notnull` by
their header text in row 7.** A layout with more indexes pushes the rest right — `TXJCM006` PH2 has
`I01`-`I11` with `default` at 39 and `notnull` at 41, `TXJCM008` PH2 `default` 38 / `notnull` 40 (2026-12-07);
read at fixed positions, `notnull` comes from the wrong column and C2 is silently wrong.

- **The column list ends at the first empty 項目名 or at `＜ｲﾝﾃﾞｯｸｽ情報＞`.** Numbered blank rows often
  follow the last column (`TXJCD404` Nos 43-48, `TXJCM057` Nos 41-51, `TSJCA057` Nos 44-45); counted as
  columns they produced empty-named C1 "missing column" findings on 8 blocks.
- **`I01` is the primary key only when the `＜ｲﾝﾃﾞｯｸｽ情報＞` label says so** — `PRIMARY KEY I01`
  (`TXJCD404` `[57,1]`) or `ﾕﾆｰｸｷｰ　I01` (`TXJCM057` `[60,1]`). `ﾕﾆｰｸｷｰ　無し` / `ﾕﾆｰｸｲﾝﾃﾞｯｸｽ I01`
  (`TSJCA057` `[54,1]`/`[55,1]`, `TXJCA205` PH3 `[43,1]`/`[44,1]`, `TXJCD104` `[40,1]` since 2026/1/21) means
  **no key**: skip C3 for that table. Match the label after NFKC with `I[0O]1` — `TSJCM999` writes
  `ﾕﾆｰｸｷｰ IO1` with a letter O (`[27,1]`/`[28,1]`, 2026-10-06); missing it skips C3 for the table. Report
  the layout typo once (低, owner: the layout file).
- **Phase.** PH3 > PH2 still picks the file, but when the layout is from a later phase than the
  workbook's own `PHASE` folder, a column that exists only in the later layout is 要確認
  ("PH3ﾚｲｱｳﾄで追加/変更 — 設計書の反映要否を確認"), not 中 (`xlsx-db-column-check` step 3 rule 3).

### 3. Calibrate the house convention from the workbook itself

Before flagging anything about the 共通項目 block, tabulate what **this workbook's own** sheets do for
each common column, per operation. The conventions below were measured on `PXJCO192`, and they held
across its sheets — but they are a project convention, not a written rule, so the workbook's own
dominant pattern wins over this table when the two disagree. Flag a deviation from the workbook's
dominant pattern; do not flag the pattern itself.

Observed standard for the leading common-column block
(`会社ｺｰﾄﾞ/登録者/登録日時/更新者/更新日時/更新ﾎｽﾄ名/更新ﾌﾟﾛｸﾞﾗﾑID/排他ﾌﾗｸﾞ/部門GRP/事業部ｺｰﾄﾞ/移行ｵﾌﾞｼﾞｪｸﾄID`):

| 項目名 | INSERT | UPDATE | DELETE |
|---|---|---|---|
| 会社ｺｰﾄﾞ | 設定 | `[KEY]` | `[KEY]` |
| 登録者 | 作業者ｺｰﾄﾞ | **`-`** | `-` |
| 登録日時 | ｼｽﾃﾑ日時 | **`-`** | `-` |
| 更新者 | 作業者ｺｰﾄﾞ | 作業者ｺｰﾄﾞ | `-` |
| 更新日時 | ｼｽﾃﾑ日時 | ｼｽﾃﾑ日時 | `-` |
| 更新ﾎｽﾄ名 | `-` | `-` | `-` |
| 更新ﾌﾟﾛｸﾞﾗﾑID | 画面ID | 画面ID | `-` |
| 排他ﾌﾗｸﾞ | 何らかの初期値 | 増分 | `-` |
| 部門GRP | 設定 | `[KEY]` | `[KEY]` |
| 事業部ｺｰﾄﾞ | 設定 | `-` | `-` |
| 移行ｵﾌﾞｼﾞｪｸﾄID | `-` | `-` | `-` |

WF tables carry four more after that block — `ﾜｰｸﾌﾛｰID`, `ｸﾞﾙｰﾌﾟID`, `ﾜｰｸﾌﾛｰ申請区分`, `元排他ﾌﾗｸﾞ` —
and the WF sheets in the same workbook are the calibration set for those.

**Do not hardcode `排他ﾌﾗｸﾞ = 1` on INSERT.** A first version of this table did, and running it over
`PXJCO192` produced four false findings in a row: `TSJCM139WF`, `TXJCM838WF` and both of
`TXJAM026WF`'s INSERT blocks set `ﾗﾝﾀﾞﾑ値`, and `TXJAM025WF` sets `※3` (a footnote reference), while
only `TXJCM137WF`/`TXJCM501` use the literal `1`. On this table the initial lock value is a design
choice per table, so for a **plain INSERT** (a new row) the only defect worth reporting is `排他ﾌﾗｸﾞ` left
**unset**. On UPDATE the opposite holds: the value must express an increment (`+1`), because a literal
that does not advance the counter defeats optimistic locking.

**DELETE→INSERT (an update rewritten as delete-then-insert) is different: its INSERT must set
`ﾗﾝﾀﾞﾑ値`** (self-check call-out 更新条件表 列55/行18 「更新ﾎﾞﾀﾝでDELETE→INSERTする機能は、INSERTで排他ﾌﾗｸﾞに
ﾗﾝﾀﾞﾑ値を登録する」; adopted 2026-10-16). Re-inserting a fixed literal hands the row a lock value another
screen may already hold — after `1` → delete → insert `1`, a stale screen's `1` still matches and its
update goes through.
- **What counts as DELETE→INSERT: a DELETE and an INSERT of the same table run in turn by the same
  trigger** (same button, same condition). Signs: one operation column labelled `DELETE　INSERT`; or a
  label in the rows between the 更新条件 cell and the `No.` header row joining `DELETE` and `INSERT` with
  `→`/`⇒`/`/`/`・` (`PXJCO163` `TXJCM013` `[13,16]` `DELETE→INSERT` — it sits *under* the 更新条件 cell, not
  in it); or separate DELETE and INSERT columns of one block whose 更新条件 gives them one trigger. Read
  every `※n` first — on the values, on the operation labels and in the 更新条件 — from the notes at the
  bottom of the sheet: `TXJCM012` `[14,16]` `DELETE　(※1)` with `[38,2]` 「削除ﾎﾞﾀﾝを押下時には削除処理のみ実行」
  is DELETE→INSERT on 更新ﾎﾞﾀﾝ. **Not** DELETE→INSERT: a block whose 更新条件 gives each operation its own
  trigger (`PXJCO163` `TSJCD014` `[12,16]` 「④に存在しない場合：INSERT…・削除ﾎﾞﾀﾝ押下時：DELETE」), an
  INSERT/UPDATE upsert, a history INSERT beside an UPDATE. A DELETE block and an INSERT block of the same
  table on one sheet with the same trigger (`PXJCO163` `TXJCD101` 【非表示】 `[12,16]`/`[47,16]` both 「更新ﾎﾞﾀﾝ押下時」 —
  that sheet is withdrawn, so on it this collapses into the one-line rule; the shape is what to look for) is the
  same pattern split in two — report it 要確認.
- **Judge the INSERT's 排他ﾌﾗｸﾞ value** (the value column, not the 参照元 column beside the label).
  Normalise first (NFKC, trim, drop quotes and a trailing note in brackets). **中**: a value that is then
  only digits (`1`, `0`, `１`, `"1"`, `1(固定)`), or nothing (`-`, blank — set ﾗﾝﾀﾞﾑ値). **Accept**: `ﾗﾝﾀﾞﾑ値`
  (`ﾗﾝﾀﾞﾑ値(1回の更新処理につき同じ値)` too) and a value advanced from the deleted row's own lock value,
  named as such (`元排他ﾌﾗｸﾞ+1`, `①.排他ﾌﾗｸﾞ+1`). A bare `+1` — plus one to what, once the row is gone? —
  is 要確認.

**Exempt `TXJAM100` (検索条件保存ﾏｽﾀ)**: it is outside 排他ﾁｪｯｸ, so a fixed value there is fine (designers'
answer 2026-10-10 No.88). Measured 2026-10-16 over the 122 工程管理 books: of 169 such INSERT values, 69
are ﾗﾝﾀﾞﾑ値, 38 belong to TXJAM100, 10 are `+1`/`元排他ﾌﾗｸﾞ+1`, 39 (outside TXJAM100) are the literal
`1`, and the rest are unset or footnotes — e.g. `PXJCO163` `TXJCM012`/`TXJCM013` `[22,36]`, `PSJCO305` `TSJCD332` `[22,36]`/`[62,36]`,
`PXJCO161` `TXJCD203`/`TXJCD206` `[98,36]`; on hidden sheets (【非表示】) `PXJCO163` `TXJCD201` `[22,36]`,
`TXJCD301` `[76,36]` (validated 2026-10-16 on PXJCO163 and PSJCO305 — but see the hidden-sheet rule:
those two sheets are withdrawn, so they collapse into one line each).

### 4. Run the checks

**C1 — 項目リストが実テーブルと一致しているか.** The 更新条件表's `項目名` rows should be the layout's
`項目名` list, in the layout's `No.` order. Report: a layout column with **no row at all** in the
更新条件表 (the sheet was written against an older table definition — the coder has no instruction
for that column); a row whose 項目名 exists in **no** layout column; and a row order that diverges
from the layout (low confidence on its own — report only when it coincides with added/removed
columns, since it is then evidence the sheet was patched by hand rather than regenerated). A missing
non-key column in a **DELETE-only** block is 低 (the statement never writes it). **A column row is a row
whose col 2 holds a number (the No.)** — note and sub-table rows that put text in col 4 (`条件`, `表1:`,
`G12).数量単位`) are not "extra" rows; reading them as such gave ~50 false C1 lines on `PXJCO161`. Skip notes-only
sheets such as `更新条件表(その他)` (no `No.`/`項目名` header row). **This check owns the "項目名 not in
the layout" finding for a 更新条件表's own rows** — `xlsx-db-column-check` skips those rows when this
check is in the run, so report it here even though it looks like a column-existence finding.

**Pair the two directions before reporting.** When a "missing" layout name and an "extra" sheet name
are near-matches — one is a prefix or substring of the other, they are within **Damerau distance ≤ 2**
(an adjacent transposition counts as one edit: `UNICORN採番ﾌﾗｸﾞ` vs the layout's typo `UNICRON採番ﾌﾗｸﾞ`,
`PXJCO125` `TSJCM999` `[31,4]` / layout `[24,3]`, is distance 1 but plain Levenshtein 2), or the row's 項目ID
matches — they are one finding (a rename, or a key written only in part), not two, **and the pair
is then treated as one column for C2/C3** (an unpaired typo silently skips the NOT NULL check). `TSJCM139WF` is the live example: the layout's PK7 NOT NULL
column is `工程ｺｰﾄﾞ工程No` and the 更新条件表 row says `工程ｺｰﾄﾞ`. Reported as two lines it reads like
an unrelated deletion plus an unrelated addition; reported as one it says what the reviewer needs to
decide — either the doc carries a stale name, or the sheet is only setting the 工程ｺｰﾄﾞ half of a
concatenated key. (That the project really does concatenate this way is visible in the same
workbook: `TXJCM838WF`'s `指示工程ｺｰﾄﾞ` is set from `G6).指示工程 ※工程ｺｰﾄﾞ部分のみ`.)

This check earns its place: on `PXJCO192`'s `TXJCM501` it found three layout columns —
`停止工程GRP`, `製造ﾛｯﾄNo2`, `解除理由` — with no row in the 更新条件表 at all. Note this only
surfaces if step 2's PH3 > PH2 precedence was applied: `TXJCM501` has a layout file under **both**
phase folders, and the 更新条件表 matches the older one.

**C2 — INSERT で notnull 列が未設定.** For every operation whose kinds include `INSERT` (or
`MERGE`): every layout column with `notnull = Y` must have a non-`-`, non-empty value. An unset
NOT NULL column is a guaranteed runtime failure, so this is the highest-severity finding this check
produces. Two exemptions, both verifiable from the layout: the column has a `default` value (col 36),
or it is the target of a DB-side trigger/sequence noted in 備考 (col 40). State the exemption rather
than staying silent — "notnull だが default 設定あり" is useful to the reviewer.

**C3 — 主キーの扱い.** From `I01` (col 28), build the table's primary key in position order — only when
the `＜ｲﾝﾃﾞｯｸｽ情報＞` label makes `I01` a key (step 2); a table with `ﾕﾆｰｸｷｰ 無し` has no C3.
- INSERT: every PK column must be set. A missing one means the row can't be identified afterwards.
- Normalise `【KEY】` / `［KEY］` to `[KEY]` before matching (report the notation once at 低) —
  `PXJCO161` `TXJCD104` block 4 writes `【KEY】`, and a literal match called all 7 PK columns unkeyed
  (2026-10-01; that layout has since become `ﾕﾆｰｸｷｰ 無し`, so C3 no longer applies to it).
- An `I01` member whose `notnull` is blank cannot be in an Oracle PK (a ※ may say `PKから削除`); don't
  require it on INSERT or in `[KEY]` — the layout's disagreement is reported once under C14 item 1. Read the newest change note — `TXJCD104` `[26,105]` says PKから削除
  but `[26,106]` re-adds it to I01.
- A `[KEY]※n` whose ※ footnote defines the key value counts as a documented key.
- UPDATE / DELETE: every PK column should carry `[KEY]`; a partial key updates or deletes a *range*.
  **A cascade delete is the normal case, not a finding.** Measured on `PXJCO161`/`163`/`125`
  (2026-10-01): ~45 standalone DELETEs keyed only on the parent key (会社/部門/管理No/枝番[/工程ｺｰﾄﾞ])
  and omitting child columns (SEQ, 作業者, 資源, ﾌｪｰｽﾞID…) — every one a 取消/削除 cascade, most with
  the 更新条件 saying so (`TXJCD102` `[12,16]` `①.G1).管理No、枝番を条件に削除する`). **A standalone DELETE
  whose 更新条件 names exactly its `[KEY]` columns (会社ｺｰﾄﾞ/部門GRP may go unnamed) is a documented
  range delete — not a finding, whichever PK columns it omits.** On `PXJCO125` (2026-10-01) a looser
  reading flagged 39 PK columns over 20 such DELETEs, all false. Without that text, still exempt it when
  the omitted columns are trailing/child PK columns — **whatever the trigger**: `PXJCO161` `TXJCM007` block
  @287 (`実行ﾎﾞﾀﾝ押下時 且つ 処理ﾓｰﾄﾞ＝"2"(修正)`) keys 親管理No/親枝番 and omits 子管理No/子枝番 — still a
  parent cascade. **Report** (中) only when the `[KEY]` set contradicts the columns the 更新条件 names
  (`TXJCM008` block@147: text says `管理No、枝番`, keys add `[172,18]=[KEY]G5).工程ｺｰﾄﾞ`), or when a
  leading/parent PK column is missing and nothing documents the range.
  For a partial-key **UPDATE**, report at 要確認 unless the 更新条件 states the range is intended
  (`次工程ｺｰﾄﾞで作業着手をUPDATE` explains it), quoting that text. Even with that text, when the same block's 取得条件
  picks one row of that range (複数件 + 先頭1件 / MAX / MIN), report it here at 要確認, gathering the evidence as C13
  step 3 does — C13 itself covers only tables without a primary key.
  **Exception — suppress it for the DELETE half of a DELETE⇒INSERT block.** Where a block pairs a
  DELETE with one or more INSERTs on the same table, deleting by a partial key is the whole point:
  the statement clears every child row for a parent key and the INSERTs rewrite them. Flagging it
  produced noise on two of `PXJCO192`'s sheets (`TXJCM838WF`, where the DELETE omits `SEQ` from a
  7-column PK, and `TXJAM026WF`, where it omits `工程ｺｰﾄﾞ`), and in both the paired INSERT sets the
  full key. Report a partial key only for a **standalone** DELETE, for an UPDATE, or when the paired
  INSERT does **not** set the full PK. **The exemption does not cover a PK column the paired INSERT
  sets to a fixed literal** (a discriminator such as `区分="1"`): leaving it out of the DELETE's
  `[KEY]` also wipes the rows of every *other* discriminator value, which the INSERT never rewrites
  (`PSJCO501` `TSJCD215` `[35,18]`). Report that one at 中, quoting the literal. **Also compare the
  DELETE's `[KEY]` values with the paired INSERT's values for the same columns**: `PXJCO161`
  `TXJCD407` deletes by `[114,18]=[KEY]G1).工程ｺｰﾄﾞ` but inserts `[114,30]=G5).ﾌｪｰｽﾞ工程ｺｰﾄﾞ` (block header
  row 99, 2026-10-06) — if they differ, rows are re-inserted that were never deleted (PK violation).
  Report a mismatch at 中.
  **And compare the DELETE's range with the unit the block says it rewrites** (2026-12-17). When the 更新条件 or
  更新概要 names that unit — 「1ヶ月分を全て登録し直す」, 当日分, 対象年月, 画面に表示した期間 — and it is a PK column
  (年月度, 生産日, 実績計上日 …) that the paired INSERT fills from this event's input (`③年月度`, `G3)年月日(1-M)`) while
  the DELETE leaves it `-`, the DELETE clears every period of the remaining key and the INSERT writes back only the
  input's period: the other months are lost. 要確認 (中 when a note or the 機能定義書 says past periods are kept),
  quoting the sentence, the DELETE's `-` cells and the INSERT's source. `PSJCO403` `更新条件表(TSJCD401)` (r86383):
  `P12` 「※常時洗替(DELETE→INSERT) 「対象+ｸﾞﾙｰﾌﾟ+依頼先加工部門+依頼元加工部門」1ヶ月分を全て登録し直す。」, DELETE
  `[KEY]` `R15`-`R29` with 生産日/年月度 `R30`/`R31` = `-`, INSERT `AJ30`/`AJ31` ③年月日/③年月度 (I01 ends 年月度・生産日);
  the 画面編集 block @43 (`R61`/`R62`) and `PSJCO405` @14 (`R30`/`R31`) are the same, while `PSJCO405` @45 keys
  `R61` `[KEY]G3)年月日(1-M)` and is fine — its free 年月度 `R62` follows from the keyed 生産日, so a period column derived from a
  keyed one is not free. Not this: a text saying the whole key is rewritten (全期間, 全件), or an input that always carries
  every period of the key; a named unit the DELETE does key (`PSJCO604` `更新条件表(TSJCA402)` 「選択した棚卸部署の分を
  DELETE⇒INSERT」 keys 棚卸部署 and leaves only the per-row 棚卸ﾄﾗﾝNo free). Over the 241 PHASE3 sheets (2026-12-17) a
  period word beside a DELETE that leaves a PK column the INSERT fills picked 5 blocks: the 3 above, `PSJCO405` @45 and
  `PSJCO604` — the last two not findings, for the reasons given.
- **Across blocks of one table, each PK column should be keyed from one consistent source.** Tabulate
  the value of every PK column over all blocks of the table (and its sibling 実績 tables): `PXJCO161`
  `TXJCD407` keys 工程ｺｰﾄﾞ from `G1).工程ｺｰﾄﾞ` in its DELETE blocks (`[284,36]`, `[368,18]`, `[452,18]`) but
  writes `G5).ﾌｪｰｽﾞ工程ｺｰﾄﾞ` in its INSERTs (`[199,18]`); `TXJCD404` does the same across its UPDATEs
  (`[196,18]`/`[253,18]` vs `[310,36]`/`[367,18]`/`[424,18]`). Report once per table at 中 unless a note
  says the two are always equal.
- **A column naming two operations** (`DELETE　INSERT`): apply the `[KEY]` rule to it only if some
  value in it carries `[KEY]`. Usually none does — the column holds the INSERT values and the
  DELETE's WHERE is in 更新条件; read it there, and report once (中) only if it is not stated. (The
  example formerly cited here, `PXJCO125` `TXJCA205` `[12,16]`, is not one: its DELETE is struck and the
  live label is `　INSERT`. No live example re-verified — 要確認.)
- **Repeated operation columns are independent statements by default** (`INSERT(更新ﾎﾞﾀﾝ押下時)` /
  `INSERT(削除ﾎﾞﾀﾝ押下時)`, `DELETE①`/`DELETE②`, `TXJCM007` DELETE1/DELETE2 each with its own key) —
  review each fully. Treat a 2nd+ column as **differential** only when a label/footnote says so, or it
  leaves `-` in common columns (会社ｺｰﾄﾞ/更新者/更新日時) that the first column sets; then don't read
  those `-` as "not set", and report the notation once per block at 低 if no footnote explains it.
- A `[KEY]` on a column that is **not** in `I01` is a filter (often a literal discriminator such as
  `[KEY]"1"(分割)`) — fold it into the partial-key judgement above; don't report it on its own, and don't read it as
  evidence that the PK is too narrow. 2026-12-17 the owner judged both such cases 問題なし: `TSJCD400` 社内加工対象ｺｰﾄﾞ
  (`[KEY]` in `PSJCO403`/`405`'s 差分UPDATE/DELETE/出荷, not in I01) and `TSJCD403` 層No (`[KEY]` in UPDATE/DELETE/出荷 and
  the screen's grouping, not in I01). A PK narrower than the table it replaces is C14's 旧ﾃｰﾌﾞﾙﾚｲｱｳﾄ comparison, not this.

**C4 — 共通項目の慣習違反.** Compare each block's common-column rows against the calibration from
step 3. The finding shape that actually shows up: **`登録者`/`登録日時` being set on UPDATE.** This is
not hypothetical — `更新条件表(TXJCM137WF)` in `PXJCO192` sets both on its UPDATE
(`[16,36]=作業者ｺｰﾄﾞ`, `[17,36]=ｼｽﾃﾑ日時(...)`) while every other UPDATE block in the same workbook,
including `TXJCM501`'s and `TXJCM137`'s, correctly leaves them `-`. Overwriting 登録日時 on every
update destroys the record's creation time. Also check: 排他ﾌﾗｸﾞ set to a non-incrementing literal
on UPDATE (the optimistic-lock counter never advances), 更新者/更新日時 left `-` on an UPDATE, and
**更新ﾌﾟﾛｸﾞﾗﾑID** set to anything but the workbook's dominant value (`PXJCO125` `TSJCA006` `[21,18]` uses
`ﾌﾟﾛｸﾞﾗﾑID` where the other 9 INSERT blocks use `画面ID` — 低, 要確認).

A full run of C1-C7 (measured before C8 existed) over `PXJCO192`'s seven live 更新条件表 sheets produced exactly three findings —
this one, the `TXJCM501` missing columns under C1, and the `TSJCM139WF` name mismatch — with no
C2 or C3 hits. That ratio is the target: this check is meant to be quiet on a clean sheet.

**C5 — 排他制御が更新と噛み合っているか.** If the table has an `排他ﾌﾗｸﾞ` column and the block has an
UPDATE, the optimistic-lock comparison should be specified somewhere, not just the `+1`. **In this
project it lives in ﾁｪｯｸ処理設計書** (`排他ﾁｪｯｸ`, message `XJZ-000020`) — accept that, or the 更新条件, or
the 機能定義書 overview; reading only the 更新条件 produced 42 false findings over three workbooks.
**Apply C5 only when the screen holds (or re-reads) that table's `排他ﾌﾗｸﾞ` for the rows the UPDATE
keys on** — typically a Hidden item in 画面項目定義 (`GXJC125A` `[525,5]=排他ﾌﾗｸﾞ`, 検索時 `(6)②.排他ﾌﾗｸﾞ`,
backing `TXJCM006` UPDATE①). A server-side UPDATE of rows the screen never loaded has nothing to
compare: on `PXJCO125` 8 such blocks (`TXJCM003`×3, `TXJCM004`×2, `TSJCD101`, `TXJAM068`×2) would all
have been false. `design-doc-internal-consistency`'s check 7 asks whether exclusive
control is mentioned *at all* for a program that updates; this check is the column-level follow-up —
report only what that check wouldn't already have said, and say plainly that it's the 更新条件表 side
of the same concern so the reviewer doesn't see it as two separate defects.

**C6 — 更新条件（トリガ）が書かれていて、画面イベントと対応しているか.** An empty `更新条件` cell is a
finding on its own. When it names a trigger (`保存ﾎﾞﾀﾝ押下時`, `一時保存ﾎﾞﾀﾝ押下時`), that event should
exist in the 画面設計書's event list for the screen the 更新概要 names. A trigger naming a button the
screen doesn't have is a stale copy-paste from another program's sheet.

**C7 — 参照元記号が定義されているか.** Every `①②③…` used in a value or source cell must be defined in
that block's own `更新概要` cell. A dangling `⑥` (used in `TXJCM501`'s UPDATE) means the reader can't
tell where the value comes from. Symbols are **block-scoped** — check against the block's own
更新概要, not the sheet's first one.

**C8 — 日時系の値に書式注記が付いているか.** Scope this check to `更新条件表(<TableID>)` sheets only.
A value cell that supplies a system timestamp must read `ｼｽﾃﾑ日時(YYYY/MM/DD HH24:MI:SS形式)` — the
bare `ｼｽﾃﾑ日時` with no format annotation is a finding. The annotation is what tells the coder which
`TO_CHAR`/`TO_DATE` format model to write; without it the column's precision (does it carry the time
part, or only the date?) is left to the implementer to guess, and two programs writing the same
column can diverge. Typical location is the 共通項目 block's `登録日時`/`更新日時` value cells
(`[17,18]`, `[17,36]` and their per-block equivalents), but apply it to **every** value cell in the
sheet whose content is `ｼｽﾃﾑ日時`, common column or not.

Unlike C4, this one is **not** calibrated against the workbook's dominant pattern: the annotated form
is always correct, so flag every bare `ｼｽﾃﾑ日時` even in a workbook where most sheets omit it. Match
on the value cell's full content — `ｼｽﾃﾑ日時` is half-width katakana (`ｼ ｽ ﾃ ﾑ`), and a cell already
carrying any parenthesized 形式 note is fine. A cell that merely *contains* `ｼｽﾃﾑ日時` inside a longer
sentence (a `※` footnote, a free-text 更新条件) is not a value cell — don't flag it.

Report it as 書式注記漏れ, one line per cell, and say the correct form explicitly so the designer can
paste it. This is **not** the same as `design-doc-internal-consistency`'s check 5: that one checks
letter-casing in 画面項目定義's 表示形式 column and explicitly does *not* touch 更新条件表's
`(YYYY/MM/DD HH24:MI:SS形式)` — the Oracle format model there is case-insensitive. Casing inside the
annotation is still never a finding; only its absence is.

Measured on `PXJCO192_処置指示登録.xlsx`, where all nine 更新条件表 sheets were scanned: 22 cells carry
the annotated form and 12 carry the bare one, so this is a live, common defect rather than a
hypothetical. The split runs almost exactly along the WF/non-WF line — every `*WF` sheet
(`TXJCM137WF`, `TSJCM139WF`, `TXJAM025WF`, `TXJAM026WF`, `TXJCM838WF`) is fully annotated, while the
plain sheets `TXJAM025` `[17,36]`/`[19,36]`, `TXJAM026` `[17,36]`/`[19,36]`, `TXJCM838`
`[17,36]`/`[19,36]` and `TXJCM501` `[17,18]` are bare. `TXJCM501` is the clearest case: its own
`[19,18]`/`[19,36]`/`[41,18]`/`[42,36]` are annotated and only `[17,18]` is not, so the sheet
contradicts itself.

**Run this check against the live dump, not a raw cell read.** Five more bare cells sit in
`更新条件表(TXJCM137)`, whose whole sheet is struck out and withdrawn — a raw `Value2` scan surfaces
them and a reviewer working from the shared dump will not see them at all. They are not findings.

**C9 — 更新概要の書式「①画面(画面ID)、②ﾛｸﾞｲﾝ情報」.** Call-out on the self-check workbook's
`更新条件表(TXJAM007)`: "①画面(画面ID)、②ﾛｸﾞｲﾝ情報 で記載すること。順番が逆や、ﾛｸﾞｲﾝ情報ではなくﾛｸﾞｲﾝは
ﾀﾞﾒです". Read each block's `更新概要` value (col 16, first line). Find the label by **prefix**: the
cell reads `更新概要⏎（仕様の背景なども記述）`, sometimes with a half-width `(`, so an exact match finds
nothing. Calibrated on 2026-10-01 over 1,053
blocks in 120 工程管理 PHASE1-3 workbooks; 634 are exactly `①画面(<画面ID>)、②ﾛｸﾞｲﾝ情報[、③…]`.
**Apply the rule only when the block's sources include the screen and the login info.** Many blocks
legitimately take values from elsewhere — `①承認処理API引数`, `①引戻し処理API引数`, `①ﾜｰｸﾌﾛｰからの引数`,
`①機能定義書(PSJCB301).Ⅳ．機能処理概要.(2)、②起動ﾊﾟﾗﾒｰﾀ` (batch), `①製品仕様ﾏｽﾀWF(削除対象)` — and are
not findings. Flag:
- **画面 without its ID** — `①画面、②ﾛｸﾞｲﾝ情報` (87 blocks, e.g. `PSJAO401` `更新条件表(TXJAM023)` `[9,16]`,
  most of `PSJCO503`): 低, name the 画面ID from the trigger/sheet context. A screen ID with a tab suffix
  (`画面(GSJA241B-工程情報)`) or two IDs (`画面(GXJC101A,GXJC101B)`) is fine;
- **order reversed** — `①ﾛｸﾞｲﾝ情報、②画面(GSJA241A)` (44 blocks, nearly all `PSJAO241`): 低. The ①②
  symbols are used in the value-source column, so when fixing the order the designer must renumber
  every source cell of that block too — say so in the finding;
- **`ﾛｸﾞｲﾝ` not followed by `情報`** — none in the current corpus, but the call-out names it explicitly;
  keep it.
Report one line per sheet when every block on it has the same deviation.

**C10 — DELETE→INSERT の記載「※DELETE→INSERT」 — 低.** (my-review-skills チェック観点 〔課題165-214〕, 回答
20261023 PSJCO304 No.109; adopted 2026-11-11.) A block that updates by DELETE→INSERT — the definition in step 3's
ﾗﾝﾀﾞﾑ値 rule: one trigger runs a DELETE and an INSERT of the same table — says so, the house form being a second
line in its 更新概要 cell: `PXJCO128` `更新条件表(TXJAM100)` `[9,16]` `①画面(GXJC128A)、②ﾛｸﾞｲﾝ情報⏎※DELETE→INSERT`.
- **Written** = the words `DELETE` and `INSERT` in that order on one line **of one cell** (any joiner — `→`, `⇒`,
  `/`, `-`, `&`, words: `PSJCO403` `TSJCD401` `[43,16]` `※常時洗替(DELETE→INSERT)`, `PSJCO309` `TXJCD407`
  「DELETE→表示されている実績表項目毎にINSERTを行う」), in the 更新概要 cell or in a cell from the 更新条件 cell down to
  the row above the `No.` header row (the label under 更新条件, `PXJCO163` `TXJCM013` `[13,16]`) — left part only, not
  the 取得ﾃｰﾌﾞﾙ/取得条件 sub-block on the right (col 53/54 on). The header row's operation labels are what make the
  block DELETE→INSERT, never its note — separate `DELETE` and `INSERT` labels, or one `DELETE　INSERT` label, are not
  written. A `※n` in those cells whose note at the bottom of the sheet says it (`PSJAO401` `TXJAM027WF` `[13,16]`
  `編集時 ※3` → `[41]` 「…DELETE & INSERTを実施」) is written. Prose that describes the rewrite without the two words
  (`PSJCO307` `TSJCD117` `[49,16]` 「前回入力情報の削除後、…件数分登録する」) is not.
- **Which blocks.** Step 3's definition, with two readings settled: a DELETE limited to 編集時 beside an INSERT on
  編集時/新規登録時 under the same button is DELETE→INSERT (on edit the row is rewritten — `PSJAO401` `TXJAM027WF`
  `[13,16]`/`[13,34]`); a DELETE of a different table on the same trigger (the WF table deleted when its master is
  inserted on ﾜｰｸﾌﾛｰ承認) is not.
- **In 更新概要 only** — fine; never ask for it in 更新条件 as well (No.109). **In 更新条件 only** — not a finding
  either (my-review-skills' own pattern check accepts it anywhere on the sheet); when you report a missing one,
  the fix goes in 更新概要.
- **Flag** a DELETE→INSERT block where it is written nowhere, `TXJAM100` (検索条件保存ﾏｽﾀ, rewritten on 検索ﾎﾞﾀﾝ)
  included — its exemption is from the ﾗﾝﾀﾞﾑ値 rule, not from this note: `PSJCO204` `更新条件表(TXJAM100)` `[9,16]`
  `①画面(GSJC204A)、②ﾛｸﾞｲﾝ情報`, against `PXJCO128`'s above. Not this check: a block whose operations run on
  different triggers (`PSJAO502` `TXJAM065` `[43,16]`/`[44]`: INSERT/UPDATE on 更新ﾎﾞﾀﾝ by mode, DELETE on
  削除ﾎﾞﾀﾝ; `PSJCO308` `TSJCD014` `[12,16]`; `PSJCO204` `TXJCM058`… INSERT on 実行ﾎﾞﾀﾝ, DELETE on 構成取消ﾎﾞﾀﾝ), and a batch sheet whose operation columns carry different 更新ﾀｲﾐﾝｸﾞ
  above each label (`PXJCB101` `TXJCM004` `[13,16]`/`[13,28]`/`[13,40]`).

Measured 2026-11-11 over the 122 工程管理 books: 176 blocks have a DELETE and an INSERT column; 35 note it in
更新概要, 96 in 更新条件 only (4 of them on hidden sheets), 6 through a `※n` note (`PSJAO401` `TXJAM025WF`/`026WF`/
`027WF`, `PXJCO192` `TSJCM139WF`/`TXJAM025WF`/`TXJCM838WF`), 39 nowhere — 12 of those are `TXJAM100` (2026-12-07: 9 of
the 40 `TXJAM100` sheets still write it nowhere; the 31 others, `PSJCO307`/`308` included, do), about 8 run on
separate triggers, the remaining ~19 (e.g. `PSJCO606` `TSJCD428` `[49]`/`[83]`, `PSJCO404` `TSJCD401` `[14]`,
`PSJCO607` `TSJAM402` `[14]`, `PSJCO311` `TSJCD010` `[46]`) are findings. Report one line per sheet (blocks listed); on a hidden
sheet follow the hidden-sheet rule.

**C11 — rows one event inserts must differ on the unique index — 中.** (my-review-skills 担当B 「結合で行が増えないか
（主キー）」 and its PSJCB301 review, 2026-12-07; the PSJCO301 follow-up the same day.) C3 asks whether the key is *set*;
this asks whether the rows of one event can *collide* on it. For each INSERT on a table with a unique index —
`PRIMARY KEY I01`, `ﾕﾆｰｸｷｰ I01`, or a `ﾕﾆｰｸｲﾝﾃﾞｯｸｽ Inn` label (step 2: `ﾕﾆｰｸｷｰ 無し` + `ﾕﾆｰｸｲﾝﾃﾞｯｸｽ I01` is no
*primary* key for C3 but still a unique index here; in a script, match the NFKC form ユニークインデックス) — sort each
index column's value by its source: **fixed for the event** (ﾛｸﾞｲﾝ情報, a screen header item, ﾊﾟﾗﾒｰﾀ, a literal, and
**ｼｽﾃﾑ日時** — one transaction's time, so it tells no rows apart even in a TIMESTAMP column; a date string cut from it,
`ｼｽﾃﾑ日付文字列(YYYYMMDD)`, is fixed for the whole **day**, so it also collides with the next run that day — and one cut to
the minute repeats within the minute: `PSJCO315` `更新条件表(TSJCV501)` 照会ID `R27` `登録日時(YYYYMMDDHHMM)+"_"+作業者ｺｰﾄﾞ+"_"+
品目ｺｰﾄﾞ` with SEQ `R28` 「照会ID毎に1から連番」 collides when the same user runs the same 品目 twice in one minute, 低) or **per row**
(`(1-N)`, a file row, a list row, a 件数分 loop). Trace a `③` read from a table this event has just inserted back to what it copied
(`PSJCO306` ③TXJCD102 / ③TXJCM008 are copies of ①); for a value re-read after this event's updates (③移動ﾛｯﾄ(最新)),
compare the value each INSERT sees (`TSJCA006` gets 状態 21 and 22 — distinct). A NULL-able column or a `"-"` filler
does not tell rows apart (`"-"` = `"-"`). When the event inserts more than one row, the per-row columns alone must tell
the rows apart:
- **Rows from an import file or a user-entered list.** Look for a check in the ﾁｪｯｸ処理設計書 that rejects two input
  rows with the same per-row index values (「取込ﾌｧｲﾙ内に管理No・工程ｺｰﾄﾞが同一の行が複数ある場合ｴﾗｰ」), or a per-row
  column that is unique by construction (行No, a 連番/SEQ the program numbers). Neither → 中/要確認: two such rows reach
  the INSERT and fail on the index — a DB error, not an error-list line. `PSJCO301` `更新条件表(TSJCV016)`
  (2026-12-07): I01 = 会社ｺｰﾄﾞ・部門GRP・作業者ｺｰﾄﾞ・管理No・工程ｺｰﾄﾞ (`TSJCV016_実績取込ﾄﾗﾝ.xlsx` `AB8`/`AB16`/`AB19`-`AB21`),
  作業者ｺｰﾄﾞ = ﾛｸﾞｲﾝ情報 on every row (`R72`); the only duplicate check (ﾁｪｯｸ No.8 `BG19`) compares with rows already in
  the table, No.81 (`N102`) compares 管理No + 着手日時 + 完了日時 only, and No.24 (`N35`) allows a row with only 着手 or
  only 完了 — so 着手 and 完了 written on two rows of one 管理No/工程 collide.
- **Two INSERTs from one source row** — two operation columns or two blocks of the same table on one trigger (着手 and 完了
  histories, before/after rows). When the blocks are gated by other updates (「作業着手を更新した場合のみ」), take the
  combinations that run together from the 機能定義書 Ⅳ branch table. Compare their values column by column over the
  index: when every index column can take the same value in both (no discriminator such as 着完区分 in the index), name
  the case — 中/要確認, 中 when it happens on every run. `PSJCO306` `更新条件表(TXJCA317)` (validation, 2026-12-07; the
  open 指摘 5-7): `@14` 着手 (`P12`) with `@142` (`P140`) or `@271` (`P269`) on one 入炉 — every I01 column is ① or
  ｼｽﾃﾑ日時 (`R26`-`R61` / `R154`-`R189` / `R283`-`R318`), so the first 入炉 of a lot collides by design. `PSJCB301`
  `更新条件表(TXJCA317)` (my-review, 2026-12-07): one imported row inserts a 着手 row (`R28`/`R39`/`R61`) and a 完了 row
  (`R158`/`R169`/`R191`); I01 (会社・部門GRP・管理No・枝番・工程ｺｰﾄﾞ・作業者ｺｰﾄﾞ・資源ｺｰﾄﾞ・作業日時) has no 着完区分, so
  着手作業者 = 完了作業者 with 着手日時 = 完了日時 gives two identical keys, and the importer's checks no longer forbid it
  (`PSJCO301` `N102` relaxed by NCRN-10884, 2026-12-02).
- **A counter restarted per event** — 「1回の処理毎に1～連番」 in an index column whose other columns repeat on the next
  run (same day, same G1): the second run's rows collide with the first's — 中/要確認 (`PSJCO405` `TSJCD404` `R29` SEQ
  with 出荷日 by day, `R28`, and 出荷 more than once a day intended). A MAX(SEQ)+1 or a sequence is safe.
- **Rows from a query keyed on part of its source's key** — the per-row columns drop a key column (枝番), or a join is
  not on the target's full key (no ﾌｪｰｽﾞID against a key that has it): look for GROUP BY / DISTINCT or a business
  note (「同一管理Noで枝番違いが共存する事は無い為」); none → 低/要確認 (`PSJCO405` `TSJCD400` `@14`/`@61`). Never above
  要確認: the owner answered 問題なし for `TSJCD400` (I01 without 枝番 although `TXJCM008` is keyed 管理No+枝番+工程, 2026-12-17);
  once such an answer is on record for the table, drop the line.
- **Key columns the layout or the sheet fills with constants for one kind of row** — a 備考 such as 「製版ISの場合:YYYYMMDD」
  / 「製版ISの場合:-」 / 「製版ISの場合:00」 on the I01 columns, or an INSERT that writes them so: with every I01 column fixed
  for the event or the day, a file of several rows collides on its second row — 中. `PSJCO404` `更新条件表(TSJCD400)` @14
  (IS製造ﾌｧｲﾙ取込, r86383): 管理No `R35` `ｼｽﾃﾑ日付文字列(YYYYMMDD)`, 枝番 `R36` `"00"`, 工程ｺｰﾄﾞ `R39` `-`, I01 = 会社ｺｰﾄﾞ・部門GRP・
  工程ｺｰﾄﾞ・管理No, from the layout's own `[26,40]`/`[28,40]`/`[29,40]`; fixed in the layout at r86419 (`[28,40]`
  「ﾌｧｲﾙ取込で管理Noが無い場合は、自動採番台帳で採番する」, 2026/12/17 林田) — the program sheet still has to follow.
  Report the layout 備考 in the same line when it prescribes the constants. A `-` in the value column where the layout means
  the literal hyphen (`R39` against 「製版ISの場合:-」) reads as 未設定 to C2/C3: say `"-"` in the same line, not as a
  separate C2 finding. Over the 241 PHASE3 sheets (2026-12-17) an INSERT with a date string in an index column turned up 3
  times: this one, `PSJCO315` `TSJCV501` (低, above) and `PSJCO309` `TSJCD047` 入炉予定時間文字列 — a per-row input time, not
  the system date, so not this.
- **Rows already in the table**: an INSERT reached by a 「存在しない場合」 test or a duplicate check on fewer columns than
  the index can still meet an existing row — name the missing columns, 中/要確認.
- **Not findings:** rows copied from a query whose per-row columns are that source's own key (unique by inheritance); a
  DELETE→INSERT that rewrites the same key set it deleted; MAX+1 / sequence values the program numbers; an upsert or an
  「未登録の場合」 INSERT processed row by row whose existence test covers every index column; a list unique by
  construction (a DISTINCT master list × calendar days, `PSJCO405` `GSJC405B` G2/G3); a written offset that makes the
  colliding value differ — the designers' answer to this check on `TXJCA317` (`PSJCO307` `更新条件表(TXJCA317)` `[261,2]`/
  `[389,2]` ※1 「作業着手分の作業実績履歴を更新している場合、ｼｽﾃﾑ日時(YYYY/MM/DD HH24:MI:SS形式)+1秒で登録する。」,
  2026/12/15) is accepted, and the index without 着完区分/処理区分 is then not reported again on the layout. A withdrawn hidden sheet gets the
  hidden-sheet line only. Validation 2026-12-07 (`PSJCB301`, `PSJCO306`, `PSJCO405`): 31 INSERT blocks on unique-indexed
  tables, 4 findings over 7 blocks (also `PSJCO405` `TSJCD401` `@14` and `TSJCD400` `@316`, imports without an in-file
  duplicate check), 21 clean for the reasons above.

**C12 — a check against rows the same event deletes before inserting — 高/要確認.** (PSJCO301 follow-up, 2026-12-07.)
When an event's ﾁｪｯｸ処理 looks for existing rows of a table (a duplicate or existence check: 「既に…で登録されています」)
and the same event later rewrites that table by DELETE→INSERT, compare the check's condition with the DELETE's `[KEY]`:
the rows the check can match **and** the DELETE would remove are the event's own previous rows. The check must exclude
them (`AND <table>.<DELETE key column> <> <its value>`), or re-running the same input always fails — a re-registration,
a retry after a failed batch. `PSJCO301`: ﾁｪｯｸ No.8 `BG19` checks 実績取込ﾄﾗﾝ by 会社ｺｰﾄﾞ・部門GRP・管理No・工程ｺｰﾄﾞ; the
DELETE (`R15`-`R26`, `[KEY]` 会社ｺｰﾄﾞ・部門GRP・作業者ｺｰﾄﾞ = ﾛｸﾞｲﾝ情報, `B49` 「※INSERT処理の前に1度だけ実行する」) clears
the login user's leftovers that No.2 lets through on purpose (`BG12`; `CH12` 「ﾊﾞｯﾁが異常終了してﾃﾞｰﾀが残った場合等に
上書きできるよう、ｴﾗｰではなく警告とする」); No.8 runs after [続行] (`C13`) and before the DELETE, so those leftovers
always hit it and the re-import the warning was written for is impossible. Report it naming the check, the DELETE and
the note that shows the intent; when a note says only other users' rows can be there by design, drop it. This needs the
ﾁｪｯｸ処理設計書 as well as the 更新条件表 — read the heading block of the screen that owns the trigger button (a
sub-screen's button has its own ﾁｪｯｸ sheet: `PSJCO306` `GSJC306B`). Not findings: a check and a DELETE on exclusive
partitions (`GSJC306B` No.5 `N21` reads the 移動元 資源, the DELETE clears the 移動先's, No.2 `N12` forbids 移動先 = 移動元).
An **排他ﾁｪｯｸ** hit by the event's own previous commit (the screen is not re-searched after the import, so the stored
排他ﾌﾗｸﾞ is stale: `PSJCO405` `GSJC405B` No.16 `N54`, Ⅳ No.8 `X216`) — 低 when a re-search clears it, 高 when nothing does.

**C13 — an UPDATE / DELETE whose `[KEY]` can hit several rows the block means as one — 中/要確認.** (my-review-skills
`PSJCB301` No.9, ported 2026-12-07.) C3 compares `[KEY]` with the primary key; it has nothing to compare on a table
whose ﾃｰﾌﾞﾙﾚｲｱｳﾄ says 「ﾕﾆｰｸｷｰ 無し」 (33 layouts on 2026-12-07, 24 of them with a ﾕﾆｰｸｲﾝﾃﾞｯｸｽ). For every UPDATE /
DELETE on such a table:
1. Compare `[KEY]` with every ﾕﾆｰｸｲﾝﾃﾞｯｸｽ in ＜ｲﾝﾃﾞｯｸｽ情報＞ (index names are I01…, sometimes typed IO1). Covering
   one → one row; done.
2. Otherwise the statement hits every row matching `[KEY]`. A DELETE that clears a set is meant (a 取消/削除 cascade,
   the DELETE half of DELETE→INSERT, a purge of a work table, a 洗替 documented in 特記事項) — not a finding. An UPDATE
   is meant when the 更新条件 or 特記事項 says 全件 / 該当する全ての行 / 複数件, or when nothing in the block points at
   one row.
3. **The finding:** the same block's 取得条件 reads the same table on the same columns as `[KEY]`, with 取得件数
   「複数件」 and a pick of one row (特記事項 「※先頭ﾚｺｰﾄﾞ1件を取得する。」, 「1件目」, MAX / MIN of a column, a sort plus
   1件), and the UPDATE's 更新条件 or values hang on that row (「③作業着手が存在する場合」). The writer pictured one row;
   the statement updates all of them. Quote the 更新条件, the `[KEY]` cells, the fetch's 取得件数 / 特記事項 and the index
   `[KEY]` does not cover. Fix: 「※…は全件を更新する」 in the 更新条件, or add the index columns that tell the rows apart
   to `[KEY]` with the picked row's values. `PSJCB301` `更新条件表(TXJCD104)` UPDATE block (header row 58): `P56`
   「…①.次工程ｺｰﾄﾞで取得した③作業着手が存在する場合、①.次工程ｺｰﾄﾞで作業着手をUPDATE。⏎※完了作業者≠NULLの場合」;
   `[KEY]` `R59` 会社ｺｰﾄﾞ, `R67` 部門GRP, `R70` 管理No, `R71` 枝番, `R79` 次工程ｺｰﾄﾞ; fetch No.3 (`BP52` TXJCD104,
   `BF55`-`BF59` the same five columns, `BD61` 作業日時 ASC, `BG62` 複数件, `BB64` 「※先頭ﾚｺｰﾄﾞ1件を取得する。」); the
   layout (`PH2\TXJCD104` `A40` 「ﾕﾆｰｸｷｰ 無し」, `A41` ﾕﾆｰｸｲﾝﾃﾞｯｸｽ I03 = 会社ｺｰﾄﾞ・部門GRP・管理No・枝番・作業実績区分・
   作業者ｺｰﾄﾞ・資源ｺｰﾄﾞ・工程ｺｰﾄﾞ). Several 着手 rows on the next process share the `[KEY]`; whether all of them or only ③
   are updated is not written (the values do not come from ③ — `R82` "22", `R83`-`R86` ④ — so 全件 is the likely intent:
   say so). The online source counts instead of picking (`PXJCO161` `TXJCD104` `BP183` 「※COUNT関数にて該当件数を取得」,
   `BG195` 1件) — there every matching row is meant and nothing is reported; the import changed the fetch and left the
   statement.
4. A 更新条件 that names the key (「①.次工程ｺｰﾄﾞで作業着手をUPDATE」) does not settle it when the block's own fetch picks
   one row — C3's range exemption assumes no such fetch.
On a table with a PK, the same pick-one evidence belongs to C3's partial-key UPDATE (要確認): cite it there and do not
report twice (`PSJCO306` `TSJCD107` UPDATE @15 — its fetch @24, 1件, narrows on ｻﾔ段1開始, which `[KEY]` omits).
Not findings: an UPDATE whose fetch only counts; a 複数件 fetch with no pick (the whole set is meant); 「先頭n桁」
substrings (`PSJCO306` 「サヤNo(先頭1桁)」) and MIN() / MAX() inside another fetch's sort; a name mismatch paired with
DELETE→INSERT (`PXJCO192` `TSJCM139WF` @14). Measured 2026-12-07 over 128 books: 764 UPDATE / DELETE operation
columns, 729 resolved to a layout (TXJZM005 and other unresolved tables not judged); 696 on PK tables (384 covered,
312 partial — C3); 33 on no-PK tables: 6 cover a ﾕﾆｰｸｲﾝﾃﾞｯｸｽ, 27 do not = 25 DELETE (not findings) + 2 UPDATE
(`PXJCO161` @189 count-only, `PSJCB301` @58 the finding). Pick-one fetches over an uncovering `[KEY]`, corpus-wide:
1 real, 2 noise. A fresh run reproduced @58 and found nothing on `PSJCO502` / `PSJCO201`, whose no-PK tables are
INSERT only.

**C14 — the key the ﾃｰﾌﾞﾙﾚｲｱｳﾄ itself defines — 低/要確認, once per layout per REV (owner: the layout file).**
(Unique-key review of the 22 ﾃｰﾌﾞﾙﾚｲｱｳﾄ in 成果物一覧 U列①, 2026-12-17.) C2/C3/C11/C13 judge the program against the key; this
judges the key, for every table the program writes (the layouts step 2 already dumped). Background the checks rely on:
`ﾕﾆｰｸｷｰ I01` becomes `CONSTRAINT <ID>_I01 PRIMARY KEY (…)` in the DDL (移行 DDL `init_20260415.sql`, `TXJCM008_I01`), and
＜ｲﾝﾃﾞｯｸｽ情報＞ lists only the unique ones — `TXJCM008` has I02-I11 and lists `ﾕﾆｰｸｷｰ I01` alone, so an unlisted I02+ is a
plain index, never a finding. Report each layout's lines once, in a 「ﾃｰﾌﾞﾙﾚｲｱｳﾄ側」 group after the sheets, citing the
layout's cells:
1. **A PK column of a table (not a view) with `notnull` blank — 低; 中 when this program can leave it NULL.** Oracle makes
   every PK column NOT NULL, so the layout disagrees with the table that will exist (fix: `notnull` Y, or take it out of
   I01). C3 already skips such a column; this is where it is reported. 中 when the program's INSERT fills it from something
   that can be empty (an outer-joined value, an optional item, a lookup with no hit) — that INSERT fails. `TSJCD403` `[23,3]`
   実績計上日 (I01 5th — always set, 低); `TXJCM838WF` `[23,3]` 品目ｺｰﾄﾞ and `[26,3]` 子処置指示No (I01 3rd/6th, written by
   `PXJCO192`/`PXJCO193`; the master `TXJCM838` says 「ﾕﾆｰｸｷｰ 無しI01」 `[31,1]` — ask which is meant); `TSJCA402` `[119,3]` 棚卸部署ｺｰﾄﾞ was one at r86383 (notnull blank; `PSJCO602` leaves 部署
   NULL when no AND-group matches, `PSJCO604` inserts only selected 部署) and is `Y` in the current file. A view's I01 is not a constraint —
   skip views (`VSJAM060`, `VSJAM072`, `VXJCM008_PXJCO163` have such members).
2. **A secondary index on 会社ｺｰﾄﾞ/部門GRP only — 低.** Every PK starts with those two, so the index adds nothing:
   `TSJCM410` / `TSJCM412` / `TSJCM412WF` I02 = 会社ｺｰﾄﾞ・部門GRP (and `PH2\TSJCD302`).
3. **A duplicate check in the ﾁｪｯｸ処理設計書 that no unique index backs — 低.** When a check rejects a row that 「既に登録
   されています」 or 「重複したﾃﾞｰﾀ」 on business columns of this table and no ﾕﾆｰｸｷｰ/ﾕﾆｰｸｲﾝﾃﾞｯｸｽ covers those columns
   (typically a surrogate PK — UUID, 採番ｷｰ), two users registering at once both pass: suggest a ﾕﾆｰｸｲﾝﾃﾞｯｸｽ on the checked
   columns. `TSJCM410` (I01 = 会社ｺｰﾄﾞ・部門GRP・社内加工単価登録ｷｰ, a UUID) with `PSJCO401` `ﾁｪｯｸ処理設計書(GSJC401A)` No.20
   `N33` 「既に社内加工単価登録ﾏｽﾀに登録されている場合ｴﾗｰ」 (detail (4) `C98`) and No.19 `N32` (品目ｺｰﾄﾞ・製造ｵｰﾀﾞｰNo・工程ｺｰﾄﾞ・
   層No・作業場ｺｰﾄﾞ・資源ｺｰﾄﾞ・数量単位).
4. **A key narrower than the table it replaces — 要確認.** When the layout book has a `旧ﾃｰﾌﾞﾙﾚｲｱｳﾄ` sheet, take the old
   index its ＜ｲﾝﾃﾞｯｸｽ情報＞ names unique (`ﾕﾆｰｸｷｰ I01,I02`, `PRIMARY KEY I01`) — or, when it names none (bare `I01`/`I02`
   lines), the one after a surrogate ｵﾌﾞｼﾞｪｸﾄID I01 — that holds the new PK's business columns, and list its other columns,
   leaving out 会社ｺｰﾄﾞ/部門GRP, 事業部区分/事業部ｺｰﾄﾞ (the new design drops 事業部 from keys) and ｵﾌﾞｼﾞｪｸﾄID. What is left
   used to tell rows apart, and migrated rows that differ only there collide. **Report it only when the program also keys an
   UPDATE/DELETE on a column outside the new PK** — the sign that rows are still told apart by something the PK dropped; say
   what replaced the old column. `TSJCM602` I01 = 会社ｺｰﾄﾞ・部門GRP・ﾉｽﾞﾙNo; `旧ﾃｰﾌﾞﾙﾚｲｱｳﾄ` (FXABM042) I02 = 会社ｺｰﾄﾞ・部門GRP・
   事業部区分・部署ｺｰﾄﾞ・ﾉｽﾞﾙNo (`[9,27]`, `[15,27]`-`[18,27]`); 加工GRP was added (`[21,53]` NCRN-8572) and `PSJCOB10` updates with `[KEY]`
   加工GRP + ﾉｽﾞﾙNo (2026-12-17: the owner deferred it — still report, 要確認). Over the 272 layouts (2026-12-17) the comparison
   also lists `PH2\TXJCD404` (old PK had 予約No) and `PH2\TXJCM031` (old I02 had 処置指示Rev) — long-settled PH2 tables, which
   the gate keeps out unless a program keys them on a non-PK column.
5. **A 備考 that fixes the key columns for one kind of row** (「〇〇の場合:YYYYMMDD」「〇〇の場合:-」) — judged under C11 with the
   program that writes those rows; cite the layout cells there.
Validated 2026-12-17 over the 241 PHASE3 更新条件表 sheets (87 written tables, 3 unresolved — TXJAM008, TXJCM138, TXJZM005):
item 1 `TSJCD403`, `TXJCM838WF`; item 2 `TSJCM410`, `TSJCM412`, `TSJCM412WF`; item 3 `TSJCM410` (`PSJCO304`'s surrogate-keyed
`TXJCM406` has no duplicate check — quiet); item 4 `TSJCM602` through `PSJCOB10` `[KEY]加工GRP` (`R26`/`AJ26`/`AJ70`/`R107`),
`TXJCD404` gated out.
Not C14: an unlisted I02+ (above); **「ﾕﾆｰｸｷｰ 無し」 with a numbered I01 and no ﾕﾆｰｸｲﾝﾃﾞｯｸｽ line** — the house form of a
history table's plain index (10 of 272 layouts on 2026-12-17: `TSJCA405`, `TSJAA002`/`005`/`025`/`030`/`721`, `TXJAA041`/`042`,
`TSJCA020`, `TXJCM838`; null-able members are normal there); a secondary index on a leading part of the PK (9 PH2 layouts —
`TXJCD104` I02, `TXJCM004` I02 …); a `[KEY]` filter column outside the PK (C3); an index without a discriminator that a
program already works around (C11's +1秒 note); a view's declared key finer than its partition (`xlsx-db-column-check`
S8); I01 positions written twice where the struck copy is the old one (`TSJCD403` 依頼先/依頼元加工部門 struck, 実績計上日/
品目ｺｰﾄﾞ live — read the live digits only).

### 5. Verify before reporting

For each candidate finding, re-read the source cells in the dump. The three things that have
produced wrong findings on this shape of sheet:

- reading the **source** column instead of the value column (`c` instead of `c+2`) and reporting
  every system-supplied column as unset;
- anchoring on row 14 and missing the second and third blocks — or worse, comparing block 1's
  operations against block 2's rows;
- treating a right-hand 取得ﾃｰﾌﾞﾙ/検索条件 sub-block's header cells as operation columns.

## Reporting

Write in the user's language, for the designer who owns the doc.

Group by 更新条件表 sheet, and within a sheet by block when there is more than one. For each finding:
name the table and the column, cite the sheet and cell (`更新条件表(TXJCM137WF) [17,36]`) with a
clickable `[filename](relative/path)` link to the workbook, and state the consequence in one clause
(NOT NULL 違反で登録できない / 登録日時が更新で上書きされる / 主キーの一部しか指定されておらず複数行が
更新される). Order by severity: C2 and C3 partial-key first, then C4, then the rest.

Omit: sheets that checked out clean, a count of how many sheets/columns were compared, and any
narration of which files you dumped or resolved. The one process fact worth a line is a
更新ﾃｰﾌﾞﾙ whose layout file couldn't be resolved at all — that's a coverage gap, and say which table.
