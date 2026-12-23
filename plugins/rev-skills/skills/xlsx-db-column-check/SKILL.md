---
name: xlsx-db-column-check
description: Check whether a design doc (機能定義書/画面設計書/更新条件表) references DB columns that do not exist in the table's ﾃｰﾌﾞﾙﾚｲｱｳﾄ, and whether each screen item's 桁数 matches the column's length (e.g. a 工程名 TextBox of 30 against NVARCHAR2(60)). For 検索条件保存ﾏｽﾀ (TXJAM100) it also flags a saved master-derived name shown as a Label (only the code should be stored) and a typed search condition that is not saved (self-check No.47). It also reads each 参照ｴﾝﾃｨﾃｨ block as SQL (step 7): NULL compared with =/<>, COUNT counting the wrong unit, a LEFT-joined column in WHERE, existence checks not narrowed to the business unit, one =/<> against a multi-valued 移動ﾛｯﾄ状態 group, 共通ｺｰﾄﾞﾏｽﾀ read without excluding the $$ row, a written 停止日時 condition with the wrong direction or a broken pair, 取得件数 1件 not guaranteed by the key, existence checks as INNER JOIN, TIMESTAMP ranges without 00:00:00/23:59:59, GROUP BY vs 取得項目, ｿｰﾄ順 that leaves the order non-unique, and 共通ｺｰﾄﾞﾏｽﾀ keys/ﾎﾞﾃﾞｨ that disagree with 02.共通ｺｰﾄﾞﾏｽﾀ設定値 (a 6-digit 工程ｺｰﾄﾞ passed to a key defined as 工程ｺｰﾄﾞ5桁, a ﾎﾞﾃﾞｨ read off its number) (S13); and it compares SQL a developer wrote in BA-CZ of a 機能定義書/画面設計書 with the block beside it (conditions, joins, items, sort on one side only) (S14). Distinct from design-doc-io-table-check, which asks whether a table is declared at all. Use when the user asks to verify a program's design doc against the DB design files, e.g. 「使っているカラムがDB設計書に存在するか確認して」「存在しないカラムを使っていたら教えて」. For a full REV without named checks the entry point is `rev-program-review`; run this standalone only when selected there or asked for by name.
---

# xlsx-db-column-check

Cross-checks the DB columns referenced by a function/screen design Excel workbook against the
actual column list defined in the project's table-layout ("テーブルレイアウト") Excel files — see
the frontmatter `description` above for what counts as a miss and how this differs from
`design-doc-io-table-check`. Developed against the common Excel template shared across WGs in this
codebase (機能定義書 / 画面設計書 / 更新条件表 / ﾃｰﾌﾞﾙﾚｲｱｳﾄ sheets); generalizes to any
`<機能定義書xlsx>` + `<DB設計書folder>` pair, not just one specific program.

## Environment

**Read `_shared/agent-guide.md` first** — scope selection, environment, the live dump, reporting
conventions. Read the ﾃｰﾌﾞﾙﾚｲｱｳﾄ files **live** with `_shared/scripts/live_dump.py` (end of step 3) —
never through the COM cross-session cache "Batch variant": that cache keeps struck text, and layout
sheets do carry it (PXJCO125's batch, 2026-10-01: `TXJCM006` `[81,40]` dead, `TXJCA317`
`[23,40]`/`[34,40]` partial).

## Procedure

### 1. Get the target workbook dump

Use the dump you were handed; standalone, dump the target with `_shared/scripts/live_dump.py <wb> <out> --hidden` (`agent-guide.md`).

### 2. Extract the referenced tables and columns from the design doc

Read the dumped sheets with the Read tool (not Bash cat) and look for these standard sections:

- **機能定義書 sheet, "Ⅲ．入出力定義"**: a table listing every DB table/file the program touches
  (ID, 名称, C/R/U/D, 用途). This is the master list of tables in scope — use it to know what to
  look up in step 3, and to note any table whose design file can't be found in the target folder.
- **画面設計書 sheet, "Ⅲ．画面表示仕様"**: numbered subsections (e.g. "(3)加工手順",
  "(4)出力実績表項目取得") each with a "参照ｴﾝﾃｨﾃｨ" block assigning aliases (A/B/C/... plus Y=画面,
  Z=ﾛｸﾞｲﾝ情報) to tables, followed by 取得項目 (columns fetched), 検索条件 (search conditions),
  結合条件 (join conditions), and ｿｰﾄ順 (sort columns) — each line references `<alias>.<column
  name>`. Collect every `<column name>` per real table alias (ignore Y/Z, those are screen/session
  fields, not DB tables).
- **更新条件表(<テーブルID>) sheet(s)**: a numbered list of columns for one target table being
  inserted/updated, with an **unlabelled value-source column immediately right of each
  `INSERT`/`UPDATE`/`DELETE` operation-marker column** showing where each value comes from. (There is
  no header reading 取得内容 on these sheets — that label belongs to Ⅲ．画面表示仕様's 取得項目 table.
  See step 5 for the exact column positions.) Collect the full 項目名 list for that table.

- **ﾌｧｲﾙ出力仕様書(<ﾌｧｲﾙID>) sheet(s), "Ⅰ．ﾌｧｲﾙ出力条件"**: most download specs only delegate
  (`画面設計書(GSJC901A) - (6)明細情報取得 参照 … ①`), and those columns are already collected from the
  画面設計書 block itself. But some carry their **own inline 参照ｴﾝﾃｨﾃｨ blocks** with the same
  取得項目/検索条件/結合条件/ｿｰﾄ順 shape — measured on 6 of the 工程管理 PHASE1-3 file specs,
  `PXJAO701_資源ﾏｽﾀﾒﾝﾃﾅﾝｽ.xlsx`'s `FXJA014` alone has 15. Harvest those exactly like a 画面設計書
  block; skipping the sheet silently leaves their columns unchecked, and no other check reads them
  (`file-output-spec-check` resolves 参照先 aliases but does not open table layouts).
- **ﾁｪｯｸ処理設計書(<画面ID>) sheet(s), "Ⅱ．ﾁｪｯｸ処理詳細"**: `(n)` sections whose `①…取得` sub-blocks have the
  same 参照ｴﾝﾃｨﾃｨ/取得項目/検索条件/ｿｰﾄ順 shape, two columns further left (label col 4, alias col 12, table
  col 14, 取得内容 col 17, condition cols 6/24/28 — resolve by label). `PXJCO161` (2026-10-06):
  `GXJC161A` has 42 such blocks and `GXJC161B` 29, and both of that REV's real alias defects were there
  (`GXJC161B` `[755,17]=A.項目名`, A=`TXJCV404` ﾌｪｰｽﾞ実績ﾄﾗﾝ; `GXJC161A` `[153,28]=B.枝番` /
  `[154,28]=C.計測工程ｺｰﾄﾞ5桁`, B and C swapped). Harvest them like a 画面設計書 block.

Build a per-table list: `{ table_id: [column names referenced] }`.

**Struck-through/grayed-out rows are already excluded — do NOT run a formatting scan of your own.**
The dump script resolves this while the workbook is open (see
`_shared/agent-guide.md`'s "Excluding struck-through / grayed-out rows from review"), so a
deprecated 参照ｴﾝﾃｨﾃｨ block and every column reference under it (取得項目/検索条件/結合条件/ｿｰﾄ順)
are simply absent from the `.txt`. Report a brief count of excluded cells — the dump prints
`dead=`/`partial=` per sheet — rather than listing them.

**The one thing you must still be deliberate about: a partially-struck cell arrives already reduced
to its live text, and that live text is the column name to match.** Never reconstruct the raw string
from `_DELETED_DIGEST.txt` and match on that. This is the single most repeated false finding in this
skill's history — `注意事項備考` reported as "not a column in TXJCM137" when only `注意事項` was live
(`SXJCB147`, `帳票設計書(RSJC035)`), `COUNT(A.層数層No)` "fixed" to `COUNT(A.層No)` when `層No` was
already the live text (`PXJCO124`), and `③④` treated as two entity references when only `④` was live
(`PSJCO205`). All three came from matching raw text; none can occur when matching what the live dump
gives you.

**更新条件表 side blocks (from col 54) are a second reference source — two shapes.** Collect their
columns against the side block's own table, never the sheet's 更新ﾃｰﾌﾞﾙ. Compare header labels after
stripping all whitespace (half/full-width spaces and newlines: `[14,16]=　INSERT`, `入力可⏎文字種`).
- **`取得ﾃｰﾌﾞﾙ名` / `参照ﾃｰﾌﾞﾙ名` block — the common one.** On `PXJCO125` (2026-10-01) 64 side blocks have
  this shape (57 `取得ﾃｰﾌﾞﾙ名`, 7 `参照ﾃｰﾌﾞﾙ名`) and only 2 the 参照ｴﾝﾃｨﾃｨ shape below. The label sits at
  col 54 (once at 55), the table at col 68, `取得条件`=`No.k` on the next row, then `条件項目名` rows whose
  col 58 reads `<日本語ﾃｰﾌﾞﾙ名>.<列>` — no alias letter (`更新条件表(TSJCD302)` `[8,68]=ﾛｯﾄ作成履歴(TXJCA004)`,
  `[11,58]=ﾛｯﾄ作成履歴.会社ｺｰﾄﾞ`). The table cell comes in three spellings — `TXJCA004:ﾛｯﾄ作成履歴`,
  `ﾛｯﾄ作成履歴(TXJCA004)`, `移動ﾛｯﾄ(TXJCM006)　※削除前のﾃﾞｰﾀ` — take the ID from either form and map the
  Japanese prefix of each `条件項目名` to it. Two more forms (`PXJCO161` `更新条件表(TXJCM006)`): several
  tables in one cell split on `、` (`[15,68]=TXJCM008:作業実績、VXJCM004_31:ｵｰﾀﾞｰ工程読込ﾋﾞｭｰ`), and a bare
  Japanese name with no ID (`[1409,68]=作業実績`) — resolve it to the layout whose `F6` name matches
  (NFKC, whitespace stripped); unresolved → say so, never guess. A table cell naming `共通項目取得….<項目>`
  (or `共通項目取得：…`) is a delegation, not a table (`TSJCD101` `[34,68]`): skip it here.
  **Match a `<日本語ﾃｰﾌﾞﾙ名>.<列>` prefix against the block's table names (longest first)** before calling
  a column missing; a prefix that matches no table is reported as an unresolved reference, not a miss.
- **`参照ｴﾝﾃｨﾃｨ` block** (`TXJCM006` `[10,55]`/`[46,56]`): alias letters, `取得ﾃｰﾌﾞﾙ`/`検索条件` headers —
  collect `<alias>.<column>` as for a 画面設計書 block.

A subquery inside a 検索条件 introduces its own alias (`(SELECT … FROM TXJCM006 Z …)`): resolve `Z.` to
the subquery's table for that cell only.

**Resolve every alias against its own block's 参照ｴﾝﾃｨﾃｨ list — letters drift between sibling blocks.**
- **Block-reference alias** (`B | ②めっき工程の工程ｺｰﾄﾞ取得`, `C | 共通項目取得:移動ﾛｯﾄ(最新)`,
  `I | (8)-②依頼先事業所ｺｰﾄﾞ件数取得`): `<alias>.<x>` and `<alias>:<x>` alike name that block's 取得項目, not
  a table column — check `<x>` against that list (or the 共通項目取得 section's outputs). A column the
  referenced block does not return is a finding: `GXJC161A` `[153,28]=B.枝番` (B returns only 工程ｺｰﾄﾞ; 枝番
  comes from C).
- **Alias used but not defined, or defined with a blank table cell** → 中, "alias未定義": `PSJCO403`
  `(6)-①` `[560,30]=C.会社ｺｰﾄﾞ` (block defines only A/B/Y/Z; its header says `A LEFT JOIN D`), and `(5-1)`
  `[308,14]=B` with no table, yet `B.` is used in `[334,19]` and `[378-391,30]`.
- **Same row copied between sibling blocks with a different letter map** → check that the letter still
  means the same thing. `PSJCO403` `(8)-①` defines F/G=TSJAM006 (依頼先/依頼元), H=(8)-②, I=(8)-③, but
  `[732,19]=G:依頼先事業所ｺｰﾄﾞ`, `[733,19]=I:依頼先事業所ｺｰﾄﾞ件数`, `[734,19]=E:(文字)入力値` were copied from
  `(8)-④`, whose map is one letter later (G=依頼先, I=(8)-②) — there `[867,19]`/`[868,19]` are right and
  `(8)-①`'s three rows are the alias-shift defect (中).

**Four more reference shapes** (`PSJCO403` `画面設計書(GSJC403A)`, 2026-10-06):
- **Colon instead of dot** — `[867,19]=G:依頼先事業所ｺｰﾄﾞ`. Treat `<alias>:<x>` as `<alias>.<x>` and note the
  notation once at 低. When `<x>` is not a column of a table alias, check the developer SQL beside the block (BA-CZ,
  S14) first: there (2026-10-06) `G:依頼先事業所ｺｰﾄﾞ` was `A6S.JIGYOSHO_CD IRAISAKI_JIGYOSHO_CD` (column AS label) — 低
  notation, not a miss.
- **Physical name** — `[118,19]=A.KEY3` (A=TXJAM008, whose layout has `[21,3]=ｷｰ3` / `[21,12]=KEY3`).
  Match against the layout's 項目ID (`[r,12]`) as well as 項目名 before calling a column missing.
- **Concatenation** — `[360,8]=A.依頼先事業所ｺｰﾄﾞ||A.依頼先加工部門ｺｰﾄﾞ`. Split on `||` and check each part;
  for step 5 treat it as a composite. A part you cannot resolve (an expression, a literal, a block
  output) is skipped with a one-line note, never reported as missing.
- **Expression written as a column** — `A.工程ｺｰﾄﾞの先頭5桁` (`GXJC161A` `[154,6]`), `A.層Noが数値のみの場合(001など)`.
  When a real column is a prefix of the token and the rest is natural language, it is an expression on that
  column: 低 notation at most, never "no such column".

**Check both sides of 検索条件/結合条件 rows.** The right-hand side (col 30; col 28 on ﾁｪｯｸ処理設計書) names a column of the joined or
outer alias and is checked the same way. When it exists but is the wrong column, compare it with the
block's own 取得項目 and the developer SQL beside it (BA-CZ): `PSJCO403` (2026-10-06) `[797,30]=D.数量入力ｺｰﾄﾞ` joins `F.加工部門ｺｰﾄﾞ` to D (TXJCD407)'s
quantity-code column, while 取得項目 uses `(文字)入力値` and the SQL `KAKOBUMON_CD = D7S.CHR_INPUT` — the same
slip repeats at `[802,30]`, `[823,30]`, `[841,30]`, `[937,30]`, `[942,30]`. Report it as a suspicious
cross-reference (中).

**ﾌｧｲﾙ入出力仕様書 / ﾌｧｲﾙ入力仕様書 sheets** name a table in `入出力先` (`ﾌｧｲﾙ入出力仕様書(FSJC018)`
`[15,18]=TSJCD401:社内加工予定金額`), but their Ⅲ rows are file columns (`A列: 1=依頼先…`), not DB column
references — nothing to harvest unless the sheet carries its own 参照ｴﾝﾃｨﾃｨ block.

**Resolve a circled source (`③`/`④`…) through the block's own 更新概要 before calling a column unknown.**
`更新条件表(TSJCD101)` `[9,16]` defines `④ﾃｰﾌﾟﾛｯﾄ情報取得(No.3)`; `No.3` is the side block whose table cell
is `共通項目取得(工程管理).ﾃｰﾌﾟﾛｯﾄ情報取得`. Mapping `④`'s values (`[28,18]=[KEY]製造年月`) by name to a
look-alike table (TXJCM057 ﾛｯﾄ情報) produced 2 false misses. Follow `④` → `No.k` → that side block's
table; when it is a 共通項目取得 delegation, check against that section's output list or leave it
unchecked and say so — never against a guessed table.

### 3. Locate and dump the actual DB design files

**Quick reference — resolving a table ID to its one authoritative layout file:**

1. Search root: `<WG番号>_<WG名>WG\07_データベース・ファイル設計書(仮)` — a TOP-LEVEL project
   folder, sibling of `01_Doc`, **NOT** nested inside it. Search recursively (it may have `PH2`/
   `PH3`/`ファイルレイアウト` subfolders). **Only `11_工程管理WG` has such a folder** (2026-10-01:
   `08_データ移行WG` and `10_共通WG` have none), and it also holds other WGs' tables used by 工程管理
   (`TXJAM007`, `TXJAM023`, `TXJAM068`, `VXJAM024`) — search it whatever the table's JOBコード.
2. Match the design doc's ID **exactly** — never a prefix/substring match. A `WF` suffix
   (`TXJAM061` vs `TXJAM061WF`) or a numeric suffix (`VXJCM004` vs `VXJCM004_31`/`VXJCM004_31_ALL`)
   makes it a different table; the bare/unsuffixed form often has no design file of its own at all.
   **A filename glob is not an exact match** — `<ID>_*.xlsx` also matches suffixed *other* tables,
   because `_`-suffixed IDs are themselves real. Confirm the ID written in **the `ﾃｰﾌﾞﾙﾚｲｱｳﾄ` sheet's**
   `A6` cell (the one under the `ﾃｰﾌﾞﾙID` label in `A5`) and reject any candidate that disagrees,
   whatever its phase folder. **`A6` is sheet-dependent — read it from the wrong sheet and you reject
   the right file.** A layout workbook also carries `JAGﾃｰﾌﾞﾙﾚｲｱｳﾄ` and one or more `旧ﾃｰﾌﾞﾙﾚｲｱｳﾄ`
   sheets; in `TXJCM003_製造ｵｰﾀﾞｰ.xlsx` those hold `TXJCM003`, `FDMBM03`, `FDCJM03` and `No.`
   respectively. **Select the sheet by the exact name `^ﾃｰﾌﾞﾙﾚｲｱｳﾄ$`** — an unanchored match also takes
   dated snapshots (`ﾃｰﾌﾞﾙﾚｲｱｳﾄ_20251002時点` in PH2 `TXJAM068`, six on PH2 `TXJCA004`,
   `ﾃｰﾌﾞﾙﾚｲｱｳﾄ_20260915` in PH3 `TXJCM058`), prefixed copies (`JAGUR_`/`CP2_ﾃｰﾌﾞﾙﾚｲｱｳﾄ` in `TXJCD037`,
   `JAG_ﾃｰﾌﾞﾙﾚｲｱｳﾄ` in `TXJCM057`) and `旧ﾃｰﾌﾞﾙﾚｲｱｳﾄ(XAE)` (PH2 `TXJCM006`, `max_row` 1,048,569 — slow to iterate). A dated
   snapshot carries the **same** `A6` as the live sheet, so the `A6` check cannot tell them apart — only
   the sheet name can. Resolving `SXJCB147`'s tables
   by filename alone picked the wrong file for three of them —
   `TXJCM003_B_ｵｰﾀﾞｰ投入出荷予定.xlsx` for `TXJCM003` (製造ｵｰﾀﾞｰ),
   `TXJCM007_B_移動ﾛｯﾄ構成取消履歴.xlsx` for `TXJCM007` (移動ﾛｯﾄ構成),
   `TXJAM008_B_共通ｺｰﾄﾞﾏｽﾀ(選択肢).xlsx` for `TXJAM008` (共通ｺｰﾄﾞﾏｽﾀ) — each of which would have
   produced false "column does not exist" findings against another table's column list.
   `TXJAM008_IN_共通ｺｰﾄﾞﾏｽﾀ受信.xlsx` (`TXJAM008_IN`) is a fourth trap on that same table. The `A6`
   check overrides the phase order in step 3: a higher-priority file whose `A6` disagrees is not the
   file.
   **Two layouts with the same `A6` in the same phase folder** defeat both the `A6` check and PH3 > PH2.
   Choose by name: compare each layout's `F6` (`[6,6]`, the table name) with the DB一覧 名称 for that ID
   after NFKC and stripping whitespace and `()`/`（）`; use the one that matches. The duplicate itself is
   a 要確認 finding owned by `design-doc-io-table-check` when it is in the run (report it here only
   without it). Live case (2026-10-06), `11_工程管理WG\…(仮)\PH3`: `TSJCD401_社内加工(予定金額).xlsx`
   (`F6`=`社内加工予定金額`, 18 columns, 予定金額/依頼先加工部門/生産日…) and
   `TSJCD401_社内加工予定金額ﾃﾞｰﾀ(IS).xlsx` (`F6`=`社内加工予定金額ﾃﾞｰﾀ(IS)`, 17 columns, 稼働日/月産予定金額…);
   `06-06_DB一覧_工程管理` `DB一覧` row 255 says `社内加工(予定金額)`, so the first is the file. When
   neither or both match, check against neither and report it as unresolved.
   **A developer schema prefix is not part of the ID**: the developer SQL in BA-CZ carries `HAYA_TSJCD403`,
   `HAYA_TSJCM410` (`PSJCO403` `画面設計書(GSJC403A)` `[299,55]`, `[421,55]`, 2026-12-07). Strip a leading `<NAME>_` when
   what remains is a table ID, then match exactly; mention the prefix once (低). This is a prefix rule
   only — `TXJCM003_B`/`TXJAM008_IN` suffixes stay different tables.
3. If the same ID exists under more than one phase folder, resolve by **PH3 > PH2 > top-level** —
   never by file-modified date. **When the layout is from a later phase than the doc's own `PHASE`
   folder**, a column or length that exists only in that later layout is 要確認, not 中: word it
   "PH3ﾚｲｱｳﾄで追加/変更 — 設計書の反映要否を確認". Confirmed on PHASE2 `PXJCO125`: PH3 adds `指示者ｺｰﾄﾞ`
   (`TXJCA318`/`TXJCD318`) and `注意事項` (`TXJCM058`), and widens `TXJCA205` `ﾒｯｾｰｼﾞ内容` from
   `NVARCHAR2(150)` (PH2) to `(200)` (PH3) `[32,23]`. Diff the PH2 copy to tell the two cases apart.
4. Also check the flat `01_Doc\07_データベース・ファイル設計書\<table>.xlsx` (no `(仮)`) for an
   independent copy — this is a real, separate location, distinct from (and not to be confused
   with) the wrong, non-existent `01_Doc\07_データベース・ファイル設計書(仮)` path. **Flat means the
   folder's own level only — never its subfolders.** `90_JAGURﾃｰﾌﾞﾙﾚｲｱｳﾄ(<date>時点)`,
   `STEP1暫定テーブル` and `VIEW` sit directly under it and carry same-named, older-generation copies
   of the very same tables (`TXJAM023_工程ﾏｽﾀ.xlsx` exists in two of them). Those are superseded
   snapshots: a recursive search here silently offers them as candidates, and their `A6` matches, so
   the step-2 ID check does not catch it. Take the copy at the folder's own level and no other.
   **This is the one layout-scope rule for every REV skill** (`design-doc-io-table-check` and
   `update-condition-completeness` defer to it): those snapshot folders, and `10_共通WG` mirrors, are
   never a fallback. A table found only there is rule 7's "design file not present" — name the
   snapshot path in that line so the designer can see where the old copy sits.
5. For a table owned by **11_工程管理WG**, trust its own WG-folder copy — no further
   cross-checking needed. For a table owned by **any other WG**, also check the flat `01_Doc\...`
   copy from rule 4; if the two disagree, prefer the one with a strict column superset (treat a
   non-superset disagreement — renamed/reordered columns — as a discrepancy to report, not resolve
   yourself). Other WGs have no WG folder of their own (rule 1), so the comparison is always
   `11_工程管理WG` copy vs flat copy; when only one of the two exists, use it.
6. Never search `<WG番号>_<WG名>WG\開発DDL作成用<date>\` for a table's layout — always excluded
   from a REV per `agent-guide.md`'s "Folders to always exclude" list, regardless of which WG
   owns the table.
7. If a table's file is genuinely not found anywhere under the specified folder, that's *not* a
   "missing column" finding — report it separately as "design file not present" (usually means the
   table is common/shared infrastructure living in another WG's or the common docs' folder).

**Background — why each rule exists** (skip on a routine run; kept for onboarding/reference):

- **Wrong search root.** A real run once constructed the path as
  `01_Doc\07_データベース・ファイル設計書(仮)` (mirroring the `01_Doc`-nested pattern of other doc
  types), got zero matches, and wrongly reported 5 real tables (TSJAM036, TSJAM037, TSJAM081,
  TSJAM999, VSJCM137) as having no layout file at all — all 5 existed under the correct top-level
  WG folder (one in a `PH3` subfolder), and every referenced column in them checked out fine.
- **Substring matching instead of exact-ID matching.** This project has views like
  `VXJCM004_31`/`VXJCM004_31_ALL` where the bare, unsuffixed ID has no design file of its own.
  `PXJCO152_処置指示発行.xlsx`'s I/O table cites bare `VXJCM004`, while every live usage elsewhere in
  the same workbook correctly uses `VXJCM004_31` — a substring search for `*VXJCM004*` matches the
  `VXJCM004_31...` filenames and wrongly looks like the bare ID resolved to a real file. If the doc
  says `VXJCM004` and only `VXJCM004_31` exists on disk, that mismatch is itself a finding (the
  doc's own ID is incomplete/wrong), not a confirmed match.
- **Guessing phase precedence from file dates instead of PH3 > PH2 > top-level.** An earlier,
  less reliable attempt compared file-modified timestamps and produced a real false-positive finding
  when a `PH2` copy of `TXJCM058` turned out to be the current, more complete one despite the
  top-level copy looking no different at a glance. Do not feed more than one copy of the same table
  ID into the comparison in step 4 — resolve to exactly one file per table ID before dumping.
- **The `開発DDL作成用` exclusion (rule 6) is a standing user decision, not a discovery of "no
  value there."** It was originally added after a real case where `TSJBM012`(梱包Noﾏｽﾀ)/
  `TSJBM013`(梱包紐付けﾏｽﾀ), both owned by 受注出荷WG, existed in three places, and the owning-WG copy
  under `05_受注出荷WG\20_基本設計\07_データベース・ファイル設計書(仮)\` was missing a `梱包Rev`/
  `KONPO_REV` column that a `11_工程管理WG\開発DDL作成用0930\` snapshot copy did have. If a similar
  gap resurfaces under the current exclusion, note it as a coverage limitation in the report rather
  than searching the excluded folder anyway.

Once every table's ID has resolved to exactly one layout file (step 3's PH3 > PH2 > top-level
precedence, applied per table), dump each one **live**, one out_dir per layout file (the default
prefix collides for `TXJCM007` vs `TXJCM007_B`):
`python _shared/scripts/live_dump.py <layout.xlsx> <out>/<TableID> --sheets "^ﾃｰﾌﾞﾙﾚｲｱｳﾄ$" --prefix <TableID>`
— the same call `update-condition-completeness` step 2 uses, so one set of dumps serves both checks.
~1–7 s each; about 50 layouts took under 30 s on `PXJCO125`. That sheet has
a fixed layout: row 6 = `[6,1]=<TableID>`/`[6,6]=<Table name>`, header at row 7
(`No. | 項目名 | 項目ID | 属性 | 桁数 | DB桁 | I01... | notnull | 備考`), and one data row per
column starting at row 8. Column `[r,3]` is the 項目名 (Japanese column name) — this is the
authoritative list of columns that actually exist. **Stop the list at the first empty 項目名 or at
`＜ｲﾝﾃﾞｯｸｽ情報＞`**, whichever comes first: many layouts keep numbered blank rows after the last column
(`TXJCD404` Nos 43-48 at rows 50-55, `TXJCM057` Nos 41-51), and reading them as columns produced false
"missing column" findings on 8 blocks.

### 4. Compare the referenced columns against the real column list

For each `{table_id: [referenced columns]}` from step 2, check each referenced column name against
the actual 項目名 list from step 3's dump for that table.

**A 更新条件表's own 項目名 rows (the 更新ﾃｰﾌﾞﾙ's column list) belong to `update-condition-completeness`
C1 when that check is in the run** — skip them here, or the same "not in the layout" line is reported
twice. Still check that sheet's value-source cells and side blocks (they name *other* tables), and
check the 項目名 rows yourself when running without it.

**A table-ID cross-reference that points at no sheet** (`【更新条件表(TXJCM999)】参照`) is not a column
finding — it belongs to `design-doc-internal-consistency`'s cross-reference check. Leave it.

- **Exact miss** (referenced name has no match at all in the real table, including no
  similarly-named field holding the same kind of data): report as a clear finding — cite the
  design-doc sheet/cell where it's referenced and state that the table has no such column.
- **Likely rename** (referenced name differs only by a prefix/suffix or synonym, e.g. `工程` vs
  `対象工程`): mention as a secondary, lower-confidence note — it may just be documentation
  shorthand rather than a real defect — but still flag it so the user can judge.
- **Suspicious cross-reference**: when a design doc says `<alias>.<column>` and column is genuinely
  absent from that alias's table, but a *different* table in the same subsection has a
  same-purpose column under a different name (e.g. only table A has `実績表項目名` but the doc
  points at table C for it), call this out explicitly — it usually indicates the doc's join/alias
  is wrong, not just a naming variant.

### 5. 桁数 — the screen's declared length vs the column's length

**A column that exists can still be declared at the wrong length, and catching that is part of this
skill's job.** Step 4 answers "does this column exist?"; this step answers "is the screen's 桁数 the
same as the column's?". The two are independent: a length mismatch never surfaces as a missing
column, so it survives a clean step-4 pass untouched.

This section exists because a reviewer found by hand what a full REV had missed. On
`PXJCO128_ﾛｯﾄ停止指示登録.xlsx` the 検索条件領域's 工程名 was declared `桁数=30` while 工程ﾏｽﾀ's own
`工程名`/`KOTEI_MEI` is `NVARCHAR2(60)` — a 60-character 工程名 is silently truncated on both entry
and display. Existence-only checking cannot see this, and no other check in the single-program set
looks at lengths either.

**Budget it on a big workbook.** Step 5 is the step that runs out of time (`PXJCO161` `GXJC161B` alone is
4,205 dump rows). Work one screen at a time and write each screen's table to a scratch file before the
next; the orchestrator may run step 5 as a separate agent over the same dumps. A run that cannot finish
it says **"step 5 (桁数) not run"** (or names the screens not covered) in the report — never silence.

**Where the two numbers live.** Both sheets are already dumped by the time you get here.

- **ﾃｰﾌﾞﾙﾚｲｱｳﾄ sheet** (step 3): `[r,3]`=項目名, `[r,12]`=項目ID, `[r,19]`=属性
  (`NVARCHAR2`/`DATE`/`NUMBER`…), **`[r,23]`=桁数**, `[r,26]`=DB桁. Compare against **桁数 (col 23)**,
  never DB桁 — 桁数 is the logical character length the screen mirrors, and it is the figure that
  matched on every field of the confirmed case below. `DB桁` is a separate physical/byte figure;
  comparing against it manufactures a mismatch on every multi-byte column.
- **画面設計書 sheet, Ⅴ．画面項目定義**: the same header row you already resolve 属性 from. On
  `GXJC128A` it reads `No.`(3) / `画面項目名`(5) / `表示`(12) / `属性`(18) / `TAB`(22) / **`桁数`(24)**
  / `表示形式`(26) / `入力可`(31). **Resolve 桁数 by its header label, not by the literal column 24** (it
  is col 23 on `GXJC125A`), comparing labels with all whitespace stripped (`入力可⏎文字種`).

**Which screen items are in scope — decide on the 桁数 cell alone, not on the control type.** An
item is in scope when its 桁数 cell holds a number. `Label`, `Button`, `Accordion`, `RadioButton`,
`CheckBox`, `LinkLabel` and `Hidden` items normally carry `-` there and drop out for that reason, but
that list is an observation, not a rule, and it is not exhaustive — **a `ComboBox` with a real 桁数 is
in scope** (`GXJC128A` `[473,24]` 層No is `ComboBox` and `3`, and it checks out against
`TXJCM501.層No NVARCHAR2(3)`). Never skip an item because of its 属性 when a number is sitting in its
桁数 cell.

**A `-` is normally not a finding — with one exception.** A `-` means "no length applies", so skip it
silently. But when **the same 画面項目名 carries a number elsewhere in the program — another screen,
or another 領域 of the same screen** — the `-` is a 記載漏れ. Confirmed on `PXJCO128`: `GXJC128B`
`[535,24]` 停止日 is a `TextBox`, 入力可=`年月日(8桁)`, 必須○, yet its 桁数 is `-`, while `GXJC128A`'s
`[492,24]`/`[494,24]` 停止日(FROM)/(TO) are both `8`. Within one screen: `PSJCO403` `GSJC403A` G1
依頼先ｺｰﾄﾞ `[1369,23]=10` (ComboBox) vs G2 依頼先ｺｰﾄﾞ `[1390,23]=-` (TextBox, 必須○). Report it as a
low-severity 記載漏れ, separate from the mismatch findings, citing the numbered sibling.
**When `design-doc-writing-rules` is in the run, leave a `-` on a `TextBox`/`TextArea` to its W1e**,
which reports every such `-` (both examples above are W1e's); report here only a `-` on another
control type (a `ComboBox`) that has a numbered sibling.

**Mapping a screen item to its DB column**, strongest evidence first:

1. **Ⅲ．画面表示仕様's 検索条件 lines**, which pair the two sides explicitly:
   `[141,6]=D.工程名 | [141,24]=LIKE | [141,28]=Y.工程名(部分一致)` — left side is the DB column,
   `Y.` is the screen. The most reliable link there is.
2. **Ⅴ's own 説明/初期値 column**, e.g. `[486,43]=停止工程ﾛｽﾄﾌｫｰｶｽ時：(8).工程名`, which names the
   Ⅲ subsection the value comes from; follow `(8)` to its 参照ｴﾝﾃｨﾃｨ block.
3. **更新条件表's value-source column**, for items written back to a table. **Do not look for a
   header labelled 取得内容 — the 更新条件表 sheets have no such column.** Their header is
   `No. | 項目名 | INSERT` (`更新条件表(TXJCM501)` `[14]`, and `[92]` for `UPDATE`) or
   `No. | 項目名 | DELETE | INSERT` (`更新条件表(TXJAM100)` `[14]`); the source sits in the **unlabelled
   column immediately right of each operation marker** (`①`=画面 / `②`=ﾛｸﾞｲﾝ情報 / `-`) — col 18 on
   TXJCM501, and col 18 (DELETE) / col 36 (INSERT) on TXJAM100. `取得内容` is the header of
   **Ⅲ．画面表示仕様's 取得項目 table**, a different sheet entirely. Resolve this one positionally,
   relative to the operation-marker column you located by its `INSERT`/`UPDATE`/`DELETE` header.

**When an item maps to more than one character column, compare against all of them.** This is
common and the two sources usually agree: 停止工程 resolves to `TXJCM501.停止工程ｺｰﾄﾞ` via the 検索条件
line *and* to `TXJAM023.工程ｺｰﾄﾞ` via the master it is looked up from, both `NVARCHAR2(6)`. Rules:

- **All the mapped columns agree and the screen matches** → say nothing.
- **All agree and the screen differs** → one finding, citing the agreeing columns as a group.
- **The mapped columns disagree with each other** → that is a finding in its own right, and a more
  serious one than a screen mismatch: the same value is being stored at two different lengths.
  Report it as a DB-side inconsistency, name both tables and both lengths, and say which one the
  screen currently follows. Do not silently pick one and compare only against it.

**Compare only where the item maps to at least one character column.** Four exclusions, each of
which otherwise produces a guaranteed false finding:

- **No DB column at all.** Some inputs are pure UI with nothing behind them — `停止ﾊﾟｽﾜｰﾄﾞ` /
  `解除ﾊﾟｽﾜｰﾄﾞ` (`GXJC128A` `[543,24]`, `GXJC128B` `[542,24]`/`[543,24]`, all 20, 入力可=`ﾊﾟｽﾜｰﾄﾞ`)
  appear in no 検索条件, no 取得項目 and no 更新条件表. Skip them silently; they are not "unmapped item"
  findings.

- **Audit columns.** `登録者`/`登録日時`/`更新者`/`更新日時`/`更新ﾎｽﾄ名`/`更新ﾌﾟﾛｸﾞﾗﾑID`/`排他ﾌﾗｸﾞ` shown on a
  screen are display-only system values — skip them for 桁数.
- **Composites.** `(1).停止工程ｺｰﾄﾞ+":"+(1).工程名` legitimately needs the sum of its parts plus the
  separator, so don't compare it part-by-part. **But when it is written to an update target, compare
  the parts' maximum lengths against the target column, and never skip it when one part alone can
  already exceed it.** Skipping hid a real overflow on `PXJCO125`: `更新条件表(TXJCA003)` `[31,18]` /
  `(TXJCM007_B)` `[33,18]` write `①.削除理由(選択) + " " + ①.削除理由` into `削除理由 NVARCHAR2(150)`; the
  TextBox is 100 (`GXJC125A` `[462,23]`) and the ComboBox comes from `TXJAM008.ﾎﾞﾃﾞｨ1 NVARCHAR2(1000)`
  (`[461,25]=(7).ﾛｯﾄ削除理由`). Report it as 要確認 with the arithmetic (label length + 1 + 100 > 150?).
- **Non-character columns.** A 年月日(8桁) TextBox against a `DATE` column, or a screen 桁数 against
  `NUMBER(p,s)`, is not like-for-like. Compare only when the DB 属性 is `NVARCHAR2`/`VARCHAR2`/`CHAR`.
- **Generic-column tables.** When a value is persisted into `TXJAM100`-style `項目N` columns (all
  `NVARCHAR2(300)`), the semantic source is the **real master column** the value came from — compare
  against that, not against `項目N`. `項目N` is still worth one check of its own: a screen 桁数
  **greater than 300** would overflow at save time.

**What to report.**

- **画面桁数 < DB桁数** — the screen truncates data the table can hold. Report it; this is the
  confirmed case below.
- **画面桁数 > DB桁数** — the screen accepts more than the column can store. On an **update target**
  that overflows at save time: report it and name the table it is written to. On a **search-only
  field** nothing overflows, but the excess characters can never match anything stored, so report it
  as a milder "検索が成立しない余剰桁" and say explicitly that it is not a save-time risk.
- **Equal** — say nothing.

**Also compare the same item across the program's own screens.** A mismatch between two screens of
one program is a finding even before you reach the DB, and it usually points straight at which side
is wrong. Confirmed on `PXJCO128`: `KC品名` carries the same 画面項目ID `XJC0019` on both screens but
is `100` on `GXJC128A` `[487,24]` and `30` on `GXJC128B` `[509,24]`, against
`TXJCM501.KC品名 NVARCHAR2(100)` — so the B screen is the wrong one, and saying so in the finding
makes the fix unambiguous.

**Walk the whole 領域 and put the sibling comparison in the finding.** A single mismatch reads as a
judgement call; the same mismatch alongside "and every other input in this area matches its master
exactly" is unarguable, and it costs nothing extra because step 3 already dumped every layout. That
sweep is what settled the confirmed case — 工程名 was the sole outlier in `GXJC128A`'s
`G1)検索条件領域`. **The table below is an excerpt, not a finished sweep** — that one 領域 has 20
in-scope items and only 10 are shown, so do not stop where the example stops:

| 画面項目 (Ⅴ) | 画面桁数 | ﾃｰﾌﾞﾙﾚｲｱｳﾄ | 判定 |
|---|---|---|---|
| **工程名 `[486,24]`** | **30** | TXJAM023 工程名 `NVARCHAR2(60)` | **不一致** |
| ﾛｯﾄ停止指示者名 `[483,24]` | 60 | VXJAM034 作業者名 `NVARCHAR2(60)` | 一致 |
| 停止者名 `[491,24]` | 60 | 同上 | 一致 |
| 解除者名 `[500,24]` | 60 | 同上 | 一致 |
| KC品名 `[487,24]` | 100 | TXJAM002 KC品名 `NVARCHAR2(100)` | 一致 |
| 品目ｺｰﾄﾞ `[496,24]` | 60 | TXJAM002 品目ｺｰﾄﾞ `NVARCHAR2(60)` | 一致 |
| 停止工程 `[484,24]` | 6 | TXJAM023 工程ｺｰﾄﾞ `NVARCHAR2(6)` | 一致 |
| 停止工程GRP `[476,24]` | 5 | TSJAM801 汎用工程GRP `NVARCHAR2(5)` | 一致 |
| 取引先ｺｰﾄﾞ `[505,24]` | 15 | TXJAM007 取引先ｺｰﾄﾞ `NVARCHAR2(15)` | 一致 |
| 停止理由 `[472,24]` | 150 | TXJCM501 停止理由 `NVARCHAR2(150)` | 一致 |

**Run this per screen on a multi-screen program.** The same item can be an input on one screen and a
`Label` on another: on `PXJCO128`, 工程名 is a 30-桁 TextBox on `GXJC128A` but a `Label` on both
`GXJC128B` `[524]` and `GXJC128C` `[269]`, so only the first is a finding. A screen whose items are
**all** `-` has nothing to compare (`GXJC128C` is entirely `Label`/`Button`) — say so in one line
rather than omitting it, so the reader can tell it was looked at and not skipped.

**ﾌｧｲﾙ出力仕様書 is out of scope for this step** — its 編集仕様 header is
`No. | 出力項目名 | 参照先 | 項目名・出力値 | 編集方法` with no 桁数 column at all. Its absence is the
template, not an omission; don't report it.

### 6. 検索条件保存ﾏｽﾀ (TXJAM100) — conditional

**Only when a 更新条件表 targets `TXJAM100` (or another generic-column 検索条件保存-style table), read
`txjam100.md` in this skill's folder and run it.** It holds the redundant code+name persistence gate
(a Label name must not be saved; a TextBox name must — self-check No.47, decided with the user), the
save-coverage check 6b and the restore-table slot cross-check. A program that neither declares nor
writes TXJAM100 skips it.

**Declared but no sheet is not "skip silently".** When Ⅲ．入出力定義 marks C/U/D for TXJAM100 but no
`更新条件表(TXJAM100)` sheet exists (`PSJCO403`, 2026-10-06: `[106,5]=TXJAM100` C/R/D, and the workbook has
no 更新条件表 sheet at all), there is nothing to run 6/6b against: say in one line that the TXJAM100
checks could not run and why, mark it 要確認, and leave the missing-sheet finding itself to
`design-doc-io-table-check` step 6 when it is in the run (report it here only without it).

### 7. SQL semantics of the 参照ｴﾝﾃｨﾃｨ blocks (S1-S14)

Steps 2-5 ask whether a column exists and fits; this step asks whether the query, read as SQL, returns
what the block's title and its users (Ⅰ checks, Ⅴ 説明) say it does. Scope: every live 参照ｴﾝﾃｨﾃｨ block step 2
harvests (画面設計書 Ⅲ, ﾁｪｯｸ処理設計書 Ⅱ, 帳票設計書, 機能定義書, ﾌｧｲﾙ出力仕様書, 更新条件表 side blocks). SQL a developer
wrote in BA-CZ (cols 53-104) is in scope since 2026-12-07, but is not run through S1-S13: S14 compares it with the
block it implements. SQL right of col 104 (the revision margin) stays out. Calibrated 2026-10-17 on the 122 工程管理 PHASE1-3 books (2,468 blocks).
Origin: my-review-skills' PXJCO124 baseline comparison (2026-10-11/12; adopted 2026-10-17) — the cells below.
S6-S12 (adopted 2026-10-28) come from its チェック観点 SQL rules (`$$`, 停止日時, 1件, EXISTS, TIMESTAMP, GROUP BY, ｿｰﾄ一意),
measured 2026-10-28 over the same books (3,042 blocks, 3,123 queries after the 取得件数 split). They need the layout's
属性 column (col 19 — not 14) for S10 and the unique key (below) for S8/S9/S12 — find `＜ｲﾝﾃﾞｯｸｽ情報＞` in col 1 only (a 備考
cell mentioning ｲﾝﾃﾞｯｸｽ, `TSJCA311` `[8,105]`, is not the marker). Validated 2026-10-28 on `PSJCO502` (S1, S8, S9, S12
reproduced; the exclusions below come from that run). "Main table" throughout = the first alias of the query's
参照ｴﾝﾃｨﾃｨ that is a real table; when it is a block reference (`A=①`, `A=(19)` 共通項目取得) the key-based rules S8/S9/S12
are skipped for that query and said so in one line. A `=` on the other side of a block-reference alias
(`A.案内書No = D.送品案内書No`, D = a 1件 block) fixes the column only when that block is 1件. The 更新条件表 side blocks
come in both shapes: 取得ﾃｰﾌﾞﾙ名/参照ﾃｰﾌﾞﾙ名 (coordinates below) and 参照ｴﾝﾃｨﾃｨ (label col 55, operator 75, right side 79 —
`PSJCO502` `更新条件表(TSJCA311)`); step 2 tells them apart.

**Parse per query, not per block.** A condition row is No. (label col L), left side (L+2), operator (the
cell holding `=`/`<>`/`LIKE`/`IN`/`IS`…, ~L+20 — find it by token, as in writing-rules W6), right side
(next cell), notes further right (`※n`, `OR`, `)`); an opening bracket sits at L-1.
`[82,4]=5 | [82,6]=A.管理No | [82,24]== | [82,28]=NULL` (`PXJCO124` `画面設計書(GXJC124B)`). **Split a block
into queries at every `取得件数` row**: a following `取得項目` without its own 参照ｴﾝﾃｨﾃｨ (`a)ｻﾌﾞｸｴﾘB1…`,
`①-2 対象工程の工程Noを取得`) is a new query that reuses the alias list but not the joins — without the
split, `PXJCO161` `GXJC161B` `[387]` and `PXJCO101` `GXJC101A` `[358]` read as false LEFT-JOIN hits.
A `NOT EXISTS` / `検索条件(NOT EXISTS)` sub-heading opens a correlated sub-query (`PSJCB804` `[258,5]`):
its rows are not WHERE predicates of the outer query. **The 更新条件表 side blocks use the other shape** — `取得ﾃｰﾌﾞﾙ名` /
`参照ﾃｰﾌﾞﾙ名` (step 2): left side col 58, operator col 68, right side col 74, brackets 54/84 (full-width `（）`), AND/OR col
86, one query per `No.k` — and are in scope too (most of `PSJCO306`'s S1 rows sit there). An operator cell holding `※n`
(`PSJCO306` `GSJC306A` `[271,25]`) is read after resolving the note; AND/OR are case-insensitive
(`ﾁｪｯｸ処理設計書(GSJC306B)` `[97,46]` `or`).
S2 and S4 need the table's unique key: the `ﾃｰﾌﾞﾙﾚｲｱｳﾄ` I01..I08 flags (cols 28-35, ordinal = key order)
of the index that `＜ｲﾝﾃﾞｯｸｽ情報＞` names on a `ﾕﾆｰｸｷｰ` / `ﾕﾆｰｸｲﾝﾃﾞｯｸｽ` / `PRIMARY KEY` line (full-width spaces allowed:
`ﾕﾆｰｸｷｰ　I01` on TXJAM008; `PRIMARY KEY I01` on TXJCD404; `I01` on 298 of 480 layouts, `IO1` typo on 8). `ﾕﾆｰｸｷｰ 無し`
means no key **only when no ﾕﾆｰｸｲﾝﾃﾞｯｸｽ line follows** — TXJCD102 and TXJCD104 carry both, and their ﾕﾆｰｸｲﾝﾃﾞｯｸｽ is the
key. No usable line → skip S2/S4 for that table and say so in one line.

**S1 — NULL compared with `=`/`<>`/`≠` — 低, once per sheet.** In SQL `x = NULL` and `x <> NULL` are never
true; the form is `IS NULL`/`IS NOT NULL` (an `IS` or `IS NOT` operator cell followed by a `NULL` cell —
40 rows). Flag a condition or join row whose operator is `=`/`<>`/`≠`/`!=` and whose other side is
`NULL` (case-insensitive, trimmed — 更新条件表 blocks write `Null` 9 times on `PSJCO306`), on either side
(`NULL = C.管理No`). Measured: 173 rows, 62 sheets, 34 programs — the
停止日時 template `(A.停止日時 = NULL OR A.停止日時 => ｼｽﾃﾑ日時)` (25 rows; S1 lists only the `= NULL` cells
and notes that the `=>` beside them is writing-rules W6e's),
`A.管理No = NULL` (53, 7 of them in joins), and others: `PXJCO124` `GXJC124B` `[82,28]`, `PXJCO131`
`GXJC131A` `[307,28]`-`[309,28]` (`B.事業所ｺｰﾄﾞ/外注ｺｰﾄﾞ/分工場ｺｰﾄﾞ = NULL` on LEFT-joined 作業場ﾏｽﾀ),
`PXJCO163` `GXJC163A` `[367,6]` (join `… OR NULL = C.管理No`), `PSJAO601` `GSJA601B` `[141,24]`
`B.受信日時 <> NULL`. Why 低: it is a house-wide convention and the developer SQL in BA-CZ writes
`IS NULL` (10, in `PSJCO403`/`PSJCO404`, never `= NULL`; 2026-12-07), so it is read correctly today; but literal SQL returns nothing, so list
every cell (the sheet's line names them all) with the fix. When it sits in an `OR` that keeps a LEFT JOIN
open (`PXJCO161` `ﾁｪｯｸ処理設計書(GXJC161B)` `[364]`/`[365]` `(B.管理No = Y.管理No OR B.管理No = NULL)`),
say in the same line that read literally the branch is dead and the outer join becomes inner (S3). The same holds
for an `OR` in WHERE: `(A.管理No = Y.管理No OR A.管理No = NULL)` on VXJCM004_31 (lot row or order-common row — 6 rows on
4 sheets of `PSJCO306`) read literally returns only the lot row and drops the order-common one; say so.
Not S1: prose conditions (`(2).単位ｺｰﾄﾞ≠NULLの場合`, `ﾛｸﾞｲﾝ情報.作業者ｺｰﾄﾞ=NULL` — 141 sentences;
design language for 空), and developer SQL in BA-CZ (S14 compares it with its block; its `= ''` are ※ placeholders).

**S2 — COUNT counts the intended unit — 高 when confirmed, else 要確認.** For a `COUNT(<alias>.<col>)`
without DISTINCT, take the alias table's unique key and remove every key column fixed by an `=`/`IN`
condition, a 集約条件/集計条件 row or an `=` join. If `<col>` is a remaining key column **and** other key
columns remain, the count is rows, not distinct `<col>` values. Report it only when the item names the
unit of `<col>` (`層数` ↔ `層No`, `工程数` ↔ `工程ｺｰﾄﾞ`) or its users compare it as a quantity. Confirmed:
`PXJCO124` `ﾁｪｯｸ処理設計書(GXJC124A)` `(4)` `[281,17]` `層数 = COUNT(A.層No)` grouped by 製造ｵｰﾀﾞｰNo
(`[287]`-`[289]`) over `TXJCM004`, whose I01 is 会社ｺｰﾄﾞ/部門GRP/製造ｵｰﾀﾞｰNo/層No/工程ｺｰﾄﾞ/処置指示No — it
counts 層×工程×処置指示 rows, and check No.2 `[77,14]` compares the two orders' 層数 (SJC-000199): 高, fix
`COUNT(DISTINCT A.層No)` (and say whether 処置指示No should be fixed, S4). Also read the threshold the
count is tested against: `PSJCO302` `GSJC302A` `[169,17]` `COUNT(*)>1の場合は"0"(未完了)` over rows already
filtered to 未完了 states (`[178]` `NOT IN ※1`) shows 完了 for a 製造ﾛｯﾄNo with one unfinished lot — 要確認
(`>0`?). Not S2: existence counts (`存在ﾁｪｯｸ COUNT(*)`, compared `>0`), row counts named 件数/回数
(`PSJAO601` `GSJA601A` `[1406]` `保守回数`), `COUNT(A.会社ｺｰﾄﾞ)` used as `COUNT(*)` (`PSJAO401` `[353]`
`仕掛ﾛｯﾄ数` — one row is one lot). Measured: 233 COUNTs, 24 with a free key column besides the counted one,
1 definite. Fan-out through a 1:N join is a reading note, not a mechanical finding.

**S3 — a LEFT-joined table's column in WHERE — 要確認; 中 when the block shows outer intent.** For each
`結合条件(X LEFT JOIN R)` in the query, a 検索条件 row naming `R.` on either side turns the outer join into
an inner one (rows without R get NULL and fail the test). Exclude: `R.x IS NULL` / `= NULL` (anti-join);
`COALESCE`/`NVL` on R, or an `OR` group with such a branch (`PSJAO203` `GSJA203B` `[395]`/`[396]`); rows
under a condition heading in the 検索条件 (`【(8).内外作区分="1"(外注)の場合、以下の検索条件を追加】`,
`内外作区分が1:社外の時` — the login 外注/事業所 restriction on 作業場ﾏｽﾀ, ~20 programs, meant to drop
rows); rows that a `※n` note makes conditional (「〜の場合のみ条件に追加」, 「入力された場合のみ」) or that test an optional
screen input (`Y.…` with such a note); NOT EXISTS sub-queries. A `※n` or `Y.` that only gives the value's source does not
exclude the row (`[310]` `A2.ﾎﾞﾃﾞｨ1 = ※2` stays in). Measured: 291 predicates → 9 rows in 5 programs. **中** when the block shows the rows must
survive — COALESCE on R in 取得項目, or a sibling block with the same condition in 結合条件: `PSJCO604`
`GSJC604A` `[129,6]` `B.棚卸DATA作成日時 = (5).棚卸DATA作成日時` with `A LEFT JOIN B` `[130]` and
`[122,17]` `COALESCE(B.完成割合, 0)`, while ①今回 has no B filter (also `[201,6]`, `GSJC604B` `[615,6]`,
`[718,6]`) — move the condition into 結合条件. Otherwise 要確認, 「意図どおりなら INNER JOIN と書く」:
`PXJCO124` `ﾁｪｯｸ処理設計書(GXJC124A)` `(5)` `[308,6]` `A1.ｷｰ3 < A2.ｷｰ3` / `[310]` `A2.ﾎﾞﾃﾞｨ1 = ※2` with
`A1 LEFT JOIN A2` `[311]`; `PSJAO701` `GSJA701A` `[151]`-`[153]`; `PXJCO121` `GXJC121A` `[457]`;
`PSJCO403` `GSJC403A` `[898,8]`. Join order itself is W6b's.

**S4 — existence/count narrowed to the business unit — 要確認, reading guideline.** For a query whose
取得項目 is a COUNT or 存在有無 (or whose title says 存在/有無/件数) on a table whose unique key holds 管理No:
when 管理No is fixed but a unit key column (the table's business-unit keys — 工程ｺｰﾄﾞ, 層No, 処置指示No, 枝番, and for
焼成 tables 作業日/ｻﾔ) is not, ask whether the check
can find another process's/layer's/branch's record. 83 such queries, 20 leave a unit key free; most are
lot-level by design (`PXJCO125` ﾛｯﾄ取消 `[111]`/`[123]` — any 作業実績 blocks the 取消; `PXJCO901` `[29]`
移動ﾛｯﾄ by 管理No). Report only with a reason, best a sibling that narrows the same table: `PXJCO124`
`ﾁｪｯｸ処理設計書(GXJC124A)` `(3)②` `[258]`-`[269]` searches `TXJCD102` 個別作業実績 by 管理No+枝番 only for
check No.14 「個別作業実績に存在する場合はｴﾗｰ」, while `PXJCO161` `GXJC161A` `(11)` `[516]`-`[522]` narrows the
same table by 工程ｺｰﾄﾞ/作業者ｺｰﾄﾞ/資源ｺｰﾄﾞ — 要確認 「A.工程ｺｰﾄﾞ = B.仕掛工程ｺｰﾄﾞ が要るか」 (copied:
`PXJCO152` `ﾁｪｯｸ処理設計書(GXJC152A)` `[753]`-`[764]`). An expression on the key (`A.工程ｺｰﾄﾞの先頭5桁 IN …`, `PXJCO161`
`[1260]`) counts as narrowing.

**S5 — one `=`/`<>` against a multi-valued 区分 — 中.** `07.共通項目取得.xlsx` sheet
`共通項目取得(移動ﾛｯﾄ状態)` groups the 33 states (rows 17-49) by 有効ﾌﾗｸﾞ (通常/作業前/作業中/作業完了/完了/廃棄/出荷). A
condition `X.移動ﾛｯﾄ状態 =|<> <v>` whose value or resolved `※n` footnote is such a group (`有効ﾌﾗｸﾞ(…)="1"の
移動ﾛｯﾄ状態`, or several codes joined by `または`/`,`/`or`) must be `IN`/`NOT IN`: `PXJCO124`
`画面設計書(GXJC124A)` `[704,24]` `A1.移動ﾛｯﾄ状態 <> ※1`, ※1 `[730]` = 有効ﾌﾗｸﾞ(完了); `PSJCO803` `GSJC803A`
`[150,24]` `= ※1`, ※1 `[172]` `有効ﾌﾗｸﾞ="作業前"または"作業中"…`; `PXJCO161` `GXJC161D` `[238,24]`
`= ※1 OR` `[239]` `= "63"`. An inline list written with `=` (`"11"(Y.新規発行にﾁｪｯｸ) or "22" …`, `PXJCO131`
`GXJC131A` `[273]`, `PSJCO207` `GSJC207A` `[108]`; ｻﾝﾌﾟﾙ区分 in `PXJCO164`/`PXJCO165`) is 低 (write IN). A
hard-coded list where 07 has a group is 要確認 against 07: `PSJCB303` `機能定義書` `[164,28]` lists the
消滅/廃棄 codes but not 完了-group 26/32/83/99 and keeps the old label `"82"(ﾛｯﾄ抹消)` (now 過剰在庫);
`PXJCO131` `[273]` still files 62 積層 under (作業中) although 07 moved it to 作業前 on 2026/2/16. Not S5:
a single state compared with one value (`≠"91"(流動停止)`, `="25"(加工終了)`). Validated 2026-10-17 on `PXJCO124` (S1-S5 reproduced) and `PSJCO306` (S1 only, none false). Other 区分 have no group
master — read them, don't scan. Read 07 live (`live_dump.py <...\01_Doc\04_共通設計\07.共通項目取得.xlsx> <out> --sheets
"^共通項目取得\(移動ﾛｯﾄ状態\)$"`).

**S6 — 共通ｺｰﾄﾞﾏｽﾀ read without the `$$` definition row excluded — 低; 中 when 取得件数 is 1件.** TXJAM008 keeps one
項目定義 row per JOB/ｷｰ1/ｷｰ2 with `ｷｰ3 = "$$"`; a query that fixes JOBｺｰﾄﾞ/ｷｰ1/ｷｰ2 but leaves ｷｰ3 free returns it with
the data rows (my-review-skills pattern_check「共通ｺｰﾄﾞﾏｽﾀの$$除外なし」). For each TXJAM008 alias a query uses, pass when
a 検索条件 or 結合条件 row fixes `X.ｷｰ3` with `=` on either side (`A.便 = F.ｷｰ3` counts; 642 + 137; normalise the cell —
`A. ｷｰ2　(送付元作業場ｺｰﾄﾞ)` is `A.ｷｰ2`), narrows it with LIKE/IN/`<>`/`<` (39 — the 前方一致 and
range lookups), or carries `X.ｷｰ3 <> "$$"` (105 — the house form, `PXJCO124` `画面設計書(GXJC124A)` `[494]`
(15)保留区分ﾘｽﾄ取得); otherwise report. Measured: 1,024 alias-query pairs, 41 hits in 19 programs, 39 of them with
ｷｰ1/ｷｰ2 fixed: `PSJAO401` `画面設計書(GSJA401B)` `[552,4]` (11)集計GRP名取得 (`[565]` ｷｰ1="51", `[566]` ｷｰ2="00",
`[567]` ﾎﾞﾃﾞｨ1 = Y.…, `[570,9]` 1件), `PSJAO241` `画面設計書(GSJA241B-規格情報)` `[892,4]` (34)事業部取得, `PSJCO309`
`画面設計書(GSJC309A)` `[291,4]` (8)焼成条件(条件炉)ﾘｽﾄ取得, `SXJCB147` `帳票設計書(RSJC033)` `[533,4]`. 19 of the 41
declare 1件 with ｷｰ3 the only free key column — there the definition row makes the fetch ambiguous: one 中 line,
written under S6 (S8 leaves them out). Not S6: an alias listed in the block but unused by the query after the 取得件数 split (59),
`TXJAM008_B`/`TXJAM008_IN` (other tables), a ｷｰ3 fixed through a resolved `※n`.

**S7 — a written 停止日時 condition that does not do what it should — 中.** Masters moved from JAGUR (品目 TXJAM002,
取引先 TXJAM007, 工程 TXJAM023, 加工手順 TXJAM025, 資源 TXJAM601, 加工GRP VSJAM003 …) are logically deleted through 停止日時,
and a query that wants live rows only carries the house pair `(X.停止日時 = NULL OR X.停止日時 => ｼｽﾃﾑ日時)` — two rows of one
alias, `(` before the first, `OR` and `)` in the logic column (cols 3 and 46 on `PSJAO241` `画面設計書(GSJA241B-基本情報)` `[329]`/`[330]`; its `= NULL` /
`=>` spellings are S1 / W6e, not S7). **Judge only the conditions that are written** (my-review-skills 回答 20261023 PSJCO304
No.24・73・94, 回答 20261006 No.8・21・57・58): a query with no stop condition, and a 共通項目取得 call without 有効期限ﾌﾗｸﾞ, mean
"stop dates not looked at" and are never a finding — designers add the condition only where it is needed. For each written
condition on a column starting `停止日` against ｼｽﾃﾑ日時 or NULL — in 検索条件 or 結合条件 alike — report one line per
condition, under the first bullet that fits, and say what it does where it stands (in 検索条件 or an INNER JOIN the rows go;
in a LEFT JOIN the rows stay and the joined table's columns come back NULL):
- **the wrong direction** — `<`/`<=` ｼｽﾃﾑ日時 keeps only stopped rows: `PSJCO309` `画面設計書(GSJC309A)` `[343]`
  `B.停止日時 <= ｼｽﾃﾑ日時` on the 資源 list joined INNER to 資源ﾏｽﾀ. Not a finding when the block's title, a `※n` or the Ⅳ of the
  same sheet or of the 機能定義書 says the query is after stopped rows (a 停止済/停止中 list);
- **a broken pair** — the NULL half and the ｼｽﾃﾑ日時 half not on the same alias and column, or not joined by `OR` inside one
  bracket: `PSJCO403` `画面設計書(GSJC403A)` `[339,8]` `D.停止日時 IS NULL` followed by `[340,8]` `D.資源ｺｰﾄﾞ >= ｼｽﾃﾑ日時` with
  no `OR`/bracket (rows as of 2026-11-11; in `A LEFT JOIN D` it needs a NULL stop date **and** a 資源ｺｰﾄﾞ after today, so
  D.資源名 comes back NULL on nearly every row);
- **one half alone** — `>`/`>=` ｼｽﾃﾑ日時 without the NULL half drops every never-stopped row (中); `IS NULL` alone treats a
  row with a future stop date as already stopped (要確認 — it may be meant).
Not S7: a range the user enters (`X.停止日時 >= Y.停止日(FROM)+" 00:00:00"`, a TO-only `<= Y.停止日(TO)+" 23:59:59"` — the
time suffix is S10's), including the
bracketed `(X.停止日時 >= Y.停止日(FROM)+" 00:00:00" OR X.停止日時 IS NULL)` that a ※n uses when only FROM is entered
(`PSJAO241` `画面設計書(GSJA241A)` `[289]`/`[290]` ※2; 8 in 5 screen sheets and the ﾌｧｲﾙ出力仕様書 `FSJA003`/`FXJA014`) — its NULL half is right there; `>` vs `>=` at the boundary, a display rule in a `※n` (`PSJAO203` `GSJA203B` `[1786,3]` 「停止日時<ｼｽﾃﾑ
日時の場合、表示」), a check-sheet sentence that writes the pair in prose (`PXJCO101` `ﾁｪｯｸ処理設計書(GXJC101C)` `[22,59]`), and other
validity columns (`有効期限日`, `PSJCO304` `ﾁｪｯｸ処理設計書(GSJC304B)` `[197]` — the 回答 is about 停止日時 only).
Measured 2026-11-11 on the 121 工程管理 books: 38 NULL halves — 29 in the live-rows pair, 8 in the FROM-only bracket, 1
broken pair — plus 36 user-range rows and 1 wrong direction; no half stood alone. The two findings are the two cited above.

**S8 — 取得件数「1件」 that the conditions cannot guarantee — 中; 低 when a ｿｰﾄ順 or a 先頭 note already exists.**
Take the main table's unique key (the same I01 reading as S2/S4) and remove every column fixed by `=` in 検索条件 or
a 結合条件; a query declared 1件 with a key column still free can return several rows (課題152-1055). The fix: 「複数件」
と書き、先頭1件を使うならｿｰﾄ順と `※.先頭ﾚｺｰﾄﾞ1件を取得する。` を添える. Measured: 1,735 1件 queries, 1,157 fully fixed,
225 all-aggregate (MAX/COUNT), 46 reported in 26 programs plus 50 in 更新条件表 side blocks: `PSJAO241`
`画面設計書(GSJA241B-基本情報)` `[350,9]` (5)加工部門ｺｰﾄﾞ (VSJAM003, 加工GRP free), `PSJCO502` `画面設計書(GSJC502B)`
`[355,9]` (7)送品案内情報取得 (TSJCD212, SEQ free — graded 要確認, see the I02 rule below), `PSJAO501` `ﾁｪｯｸ処理設計書(GSJA501B)` `[212,8]` (7)ｺﾋﾟｰ元排他ﾌﾗｸﾞ取得
(TXJAM060, 改訂No free), `PSJCO201` `画面設計書(GSJC201A)` `[255,9]` (7)先頭工程取得 (TXJCM004, 工程ｺｰﾄﾞ free — the title
says 先頭, so 複数件 + ｿｰﾄ順 + the sentence), `PXJCO125` `更新条件表(TSJCD101)` `[18,59]` ﾛｯﾄ作成履歴 by 管理No/枝番 without
作成日時 (its sibling `(TSJCD302)` `[17,59]` sorts by 作成日時 and says `※先頭1件のみ取得`). **The 先頭 sentence** (call-out
画面設計書 列38/行272: exactly `※.先頭ﾚｺｰﾄﾞ1件を取得する。`) — 低, once per sheet: 「先頭1件」 appears in 35 取得件数 cells
(`PXJCO161` 12, `PSJCO307` 11, `PSJCO308` 5, `PSJCO306` 4, `PXJCO904` 2, `PSJCO309` 1) and none carries the sentence;
across the books it is exact 5 times (`SXJCB147` `帳票設計書(RSJC033)` `[81,4]`), without the dot 17 (`PXJCO122`
`画面設計書(GXJC122A)` `[422,4]`), `※.先頭ﾚｺｰﾄﾞのみ取得` 5 (`PSJCO204` `GSJC204A` `[385,4]`), `※先頭ﾚｺｰﾄﾞを取得する。` 4
(`PXJCO123` `GXJC123A` `[145,4]`). The 先頭-sentence line is a separate 低 from the S8 finding (the call-out is in `XXXXX000_ｾﾙﾌﾁｪｯｸ用.xlsx`'s 画面設計書
sample). **要確認 instead of 中** when a secondary index (I02…) covers exactly the fixed columns and the design plainly
relies on it: `PSJCO502` `GSJC502B` `[355,9]` (7)送品案内情報取得 fixes 会社/部門GRP/案内書No/管理No/枝番 = TSJCD212's I02 while
I01 ends in SEQ — ask for I02 to be made unique, or 複数件 + ｿｰﾄ順; and when the layout's own ﾕﾆｰｸｷｰ is only
会社ｺｰﾄﾞ/部門GRP (VSJCM024) — the key is the layout's problem, say so once. Not S8: a hierarchical query (`START WITH` /
`結合条件(CONNECT BY)`, `GSJC502B` `[369]`-`[380]` (7)-①移動ﾛｯﾄ構成展開 — it returns the chain by design); a missing column
fixed by IN/LIKE (7); a title saying 存在/ﾁｪｯｸ/件数 (16 — S4); 最新/最大 with a MAX sub-query (7); TXJAM008 with only ｷｰ3
free (19 — S6 reports them); only 会社ｺｰﾄﾞ/部門GRP free (9 — a dropped `Z.` row, 要確認); tables with no usable key (77 —
no ﾕﾆｰｸｷｰ/PK line, or a block reference as main table); the KC品名→品目→層No chain (designers' answer 2026-10-02 No.1:
the previous process has one 品目, so IN + 先頭1件 is correct there).
**A view as the main or a joined table** (2026-12-17). When the view's layout has an `SQL` sheet that keeps one row per
partition (`ROW_NUMBER() OVER (PARTITION BY … ORDER BY …)` with `ROW_NO = 1`), the partition columns are the view's real
key. A declared ﾕﾆｰｸｷｰ that holds the partition columns plus others is still unique — not a finding on the layout
(`VSJCM073` declares 会社/部門GRP/製品仕様ｺｰﾄﾞ/製品仕様ｼｽﾃﾑRev/加工条件ｺｰﾄﾞ, `SQL` `[80,1]`-`[87,1]` partitions by
会社/部門GRP/製品仕様ｺｰﾄﾞ; the owner agreed the key is fine). Two things are still read: a query that fixes or joins the view
on columns that are **not** the partition columns (`PSJCO405` `画面設計書(GSJC405A)` (5) joins `E` = VSJCM073 by
`[572]` `A.品目ｺｰﾄﾞ = E.品目ｺｰﾄﾞ`, while the view is one row per 製品仕様ｺｰﾄﾞ) can return several view rows per main row —
S8 for a 1件 fetch, a fan-out note otherwise, 要確認; and an `ORDER BY` inside the `ROW_NUMBER()` that leaves ties within
a partition (`[86,1]` 製品仕様ｼｽﾃﾑRev DESC only — `TXJAM072`'s I01 holds 加工条件ｺｰﾄﾞ after the Rev, so one Rev has several
rows) picks an arbitrary row: 要確認, owner the view's layout, once per REV. Over the 272 layouts (2026-12-17) only two views
pick rows this way — `VSJCM073` and `PH2\VSJCM024` (PARTITION BY 会社ｺｰﾄﾞ/部門GRP/送付先作業場ｺｰﾄﾞ ORDER BY 内外作区分 — read
its ties the same way).

**S9 — existence check written as INNER JOIN on a non-unique key — 低 (performance); 要確認 when the count is a
quantity.** For a query whose title or 取得項目 says 存在/有無, or whose item is a COUNT, an INNER JOIN whose `=` rows (結合条件 and 検索条件 together) do
not cover the **joined** table's unique key (the B of `A INNER JOIN B`) multiplies rows where EXISTS would not
(課題192-439). Whether the count is used as a quantity is read from the ﾁｪｯｸ処理設計書 Ⅰ row that uses the block (`> 0`
is existence; `= n`, `≠ 件数` is a quantity). Measured: 49 such joins,
33 on the full key, 16 reported in 10 programs: `PSJAO502` `画面設計書(GSJA502C)` `[143,4]` `結合条件(A INNER JOIN B)`
②実績表項目ﾌｪｰｽﾞ項目ﾏｽﾀWF存在ﾁｪｯｸ (B's 実績表項目ID/改訂No/ﾌｪｰｽﾞID free), `PSJCO502` `ﾁｪｯｸ処理設計書(GSJC502B)` `[124,4]`
(1).移動ﾛｯﾄ構成変更ﾁｪｯｸ (案内書No/SEQ free on I01 — but covered by I02, so 低 at most; see Not S9), `PSJCO501` `ﾁｪｯｸ処理設計書(GSJC501C)` `[104,4]` (3).加工手順構成存在ﾁｪｯｸ (工程ｺｰﾄﾞ),
`PXJCO101` `画面設計書(GXJC101C)` `[519,4]` (12)枠貼り実施工程件数 (層No — the fan-out changes the 件数: read with S2). A
joined view with no key (`PXJCO130` `画面設計書(GXJC130B)` `[226,4]`, 3 cases) is 要確認, not a hit. Not S9: an INNER JOIN
on the whole key (33), or on a secondary index that the fixed columns cover (`PSJCO502` ﾁｪｯｸ `GSJC502B` `[124]`/`[150]`
fix TSJCD212's I02 — at most 低, and say the index is not declared unique); joins in a listing query; NOT EXISTS
sub-queries.

**S10 — TIMESTAMP range against a screen date without the time suffix — 中 on the TO side, 低 on the FROM side.** A
`>=`/`<=`/BETWEEN on a column whose layout 属性 is `TIMESTAMP WITH TIME ZONE`, compared with a `Y.…日` item, reads
`Y.…日(FROM)+" 00:00:00"` / `Y.…日(TO)+" 23:59:59"` (call-outs 画面設計書 列53/行81・87; 58 rows written so, `PSJAO241`
`画面設計書(GSJA241A)` `[287,6]`-`[291,6]`); a bare TO date is midnight, so the last day drops out. Measured: 167 range
predicates on TIMESTAMP columns, 10 reported in 2 programs: `PSJCO504` `画面設計書(GSJC504B)` `[223,6]` `A.移動日時 >=
Y.移動日(FROM)` / `[224,6]` `<= Y.移動日(TO)` (※2/※3 only make the rows optional), `PSJCO309` `画面設計書(GSJC309B)`
`[140,6]`/`[141,6]` `A.入炉日時 >= Y.入炉日(開始)` / `<= Y.入炉日(終了)` ※1 (repeated at `[284,7]`/`[285,7]` and on
`GSJC309C` `[139,6]`/`[140,6]`/`[283,7]`/`[284,7]`). Not S10: comparisons with ｼｽﾃﾑ日時 (40, the 停止日時 template among
them) or ｼｽﾃﾑ日付±n日 (12), column-to-column (16), date+time concatenations and arithmetic (`Y.最終更新日(FROM)+" "+
Y.最終更新時刻(FROM)+":00"`, 17), screen 日時 items (8), and the half-open form `>= 月初 … < 翌月月初` (6, `PSJCO604`
`GSJC604A` `[245]`/`[246]`), which is correct. my-review-skills' 基準情報 停止日時 FROM-only exception did not occur (0).

**S11 — a 取得項目 that is neither in 集約条件 nor aggregated — 中.** With a 集約条件/集計条件 row, every 取得項目 must be a
grouped column or sit inside MAX/MIN/SUM/COUNT/AVG (PH2-425・744・859・1224・1336・1347); written as is the SQL does not
run (ORA-00979), and the designer's fix (add to GROUP BY, or wrap in MAX) decides the row unit. Compare alias+column, or
the column alone when the group row has no alias (`SXJCB178` `[361]` `管理No`). Measured: 193 grouped queries, 14
reported in 9 programs: `PSJCO604` `画面設計書(GSJC604A)` `[79,17]` `C.加工部門名` against group `[98]`-`[100]`
会社ｺｰﾄﾞ/部門GRP/加工部門ｺｰﾄﾞ (also `[142]` ②), `PSJCO505` `画面設計書(GSJC505A)` `[249,17]` `A.便` / `[250]` `H2.ﾎﾞﾃﾞｨ1` /
`[251]` `A.送品区分` against `[366]` (②③④ repeat it at `[582]`/`[776]`/`[966]`), `PXJCO131` `画面設計書(GXJC131A)` `[146]`
`B.作業場名` / `[149]` `A.管理No` against `[416]`, `PSJAO502` `画面設計書(GSJA502C)` `[91,17]` `A.排他ﾌﾗｸﾞ` with group
A.選択肢ｺｰﾄﾞ. A name column functionally dependent on a grouped code (加工部門名 on 加工部門ｺｰﾄﾞ) is still reported, with
`MAX(C.加工部門名)` as the suggestion. Not S11: an item a `※n` explains (`PSJCB303` `[216]` `A.工程ｺｰﾄﾞ ※1` = the MIN row's
value, 3 cases), an expression over grouped columns, Y./Z./P. values, a 更新条件表 side block of the 取得ﾃｰﾌﾞﾙ名 shape (no
取得項目 list to compare — `TSJCV311` No.2 `[142]`-`[145]`).

**S12 — 複数件 whose ｿｰﾄ順 does not make the order unique — 低; 要確認 when a query that fills a repeating area
(明細/一覧, `(1-N)` items) has no ｿｰﾄ順 at all.** Only queries whose rows are displayed, printed or written to a file
are in scope: a 複数件 fetched for an update loop (`PSJCO502` `GSJC502A` `[303,9]` (6)移動ﾛｯﾄ情報取得, 製品輸送状況更新用)
has no order to report. For a 複数件 query take the main table's unique key, drop the columns fixed by `=`, and check that the rest
appear in ｿｰﾄ順 (PH2-412・419・420・620・787・872・988: end the sort with the key). Per designers' answer 2026-10-06 No.6
name the missing **display** items first (製造ﾛｯﾄNo, 枝番 …) and propose the key column only when they cannot fix the
order: `PXJCO128` `画面設計書(GXJC128A)` `[176]`-`[187]` sorts 12 display columns and lacks only ﾛｯﾄ停止ｷｰ — 低 at most.
Measured: 1,092 複数件 queries, 310 complete, 141 incomplete in 50 programs, 153 with no ｿｰﾄ順 and a free key in 55
programs (画面設計書 63, ﾁｪｯｸ処理設計書 35, others 55). Incomplete: `PXJCO192` `画面設計書(GXJC192C)` `[134,9]`
(1)全在庫一覧取得 (TXJCM006 sorted 処置指示No/仕掛工程ｺｰﾄﾞ/管理No, 枝番 missing), `PSJCO902` `画面設計書(GSJC902A)` `[124,9]`
(2)明細ﾃﾞｰﾀ取得 (枝番 missing; `[121]`/`[122]` sort by the fixed 会社ｺｰﾄﾞ/部門GRP — 7 queries do, a 低 note), `PXJAO701`
`画面設計書(GXJA701B)` `[148,9]` (2)資源状態 (TXJAM008 by ﾎﾞﾃﾞｨ2 only — 51 display-order masters like it; tie-break with
ｷｰ2/ｷｰ3). No ｿｰﾄ順: `PXJCO164` `画面設計書(GXJC164A)` `[257,9]` (4)明細ﾃﾞｰﾀ取得 (TXJCM008), `PXJCO122` `画面設計書(GXJC122A)`
`[203,9]` (6)ｵｰﾀﾞｰ工程属性取得. Not S12: the 65 複数件 whose key is fully fixed (one row by condition, answer No.80),
aggregates/GROUP BY (109), 更新条件表 side blocks (156, no display order), ｿｰﾄ順 by another alias only (50 — read, don't
scan), a sort by 管理No alone (answer 2026-10-10 No.76: 工程管理 lists sorted by 管理No only are accepted), tables without
a usable key (43), a query whose main table is a block reference (`FSJC032` (2) `A=①`), and a ﾌｧｲﾙ出力仕様書 whose `※n`
hands the sort to the ﾀﾞｳﾝﾛｰﾄﾞ画面's arguments (`PSJCO502` `FSJC032` `[23,4]` ※1). A query with no display items and a
free key column: name the key column directly.

**Limits of the 2026-10-28 measurement, to keep in mind when re-deriving:** "fixed by `=`" was taken from both sides
of 検索条件 and 結合条件 without checking that the joined side is unique, so S8/S12 under-count. Re-read the block before reporting.

**S13 — 共通ｺｰﾄﾞﾏｽﾀ keys and ﾎﾞﾃﾞｨ that do not match 02.共通ｺｰﾄﾞﾏｽﾀ設定値 — 高 when a key whose fixed length 02 states
(先頭n桁 / n桁) is passed untruncated, as graded below; 中 for a ﾎﾞﾃﾞｨ read off its defined number or an XJC/H6
(保留区分) lookup that allows ALL; else 要確認.** (my-review-skills チェック観点「共通ｺｰﾄﾞﾏｽﾀのｷｰ定義」,
`PSJCB301` my-review No.1; ported 2026-12-07.) A TXJAM008 lookup is only as good as the values it passes for ｷｰ2/ｷｰ3:
`02.共通ｺｰﾄﾞﾏｽﾀ設定値_<WG>.xlsx` says what each key of a JOB/ｷｰ1 holds — often with a length (`工程ｺｰﾄﾞ5桁`,
`工程ｺｰﾄﾞ(先頭5桁)`, `工程ｺｰﾄﾞ(6桁)`) — and what each ﾎﾞﾃﾞｨ holds. A 6-digit 工程ｺｰﾄﾞ against a key defined as 5 digits never
matches (`PXJCO161` fixed the same by NCRN-7851).
- **Finding the definition.** The owner file follows the JOB (XJC/SJC 工程管理, XJA/SJA 基準情報, XJZ/SJZ 共通, XJD/SJD
  品質管理, XJB/SJB 受注出荷; `…\01_Doc\04_共通設計\`), sheet `共通ｺｰﾄﾞﾏｽﾀ(JAGUR)【<JOB>】<WG>` (`(刷新)` for SJA); skip
  `_BK` / `権限` / `参考` sheets and a `★仮★` copy in another WG's file (XJA/36 in 工程管理 r1691 keeps ﾎﾞﾃﾞｨ1 only, 基準情報
  r286/287 has four). Columns: A name, B JOB, C ｷｰ1, D ｷｰ2, E ｷｰ3, ﾎﾞﾃﾞｨn in column n+5 (F = ﾎﾞﾃﾞｨ1 … AI = ﾎﾞﾃﾞｨ30). Take
  the rows whose B/C (and D, when the query fixes ｷｰ2) match and read the meaning from, in order: (1) the meaning row after
  the `$$` row — B empty, or D/E/F holding Japanese headings rather than values (SJA/J0 r894 and SJC/58 r641 carry them
  in E/F) — where D is ｷｰ2's meaning when ｷｰ2 varies, E is ｷｰ3's and F… the ﾎﾞﾃﾞｨ's (SJC/86/09 r839/r840: `E840` `工程ｺｰﾄﾞ5桁`).
  In the 【SJC】 sheet the fill, not column B, tells the rows apart: a 黄色 (FFFF00) heading row — `$$`, or a heading in
  ｷｰ3 (SJC/B6/00000 r1389 `対象ｺｰﾄﾞ`, B6/00007 r1570 `00`; 16 such rows) — then a ﾃｰﾏ色3 meaning row that may carry B–E
  with ｷｰ3 `00` (SJC/B5 r1387, BI r1775, BO r1800), then white data rows. Colored rows are headings, not data: never
  report them as a duplicate key or count them among the rows a lookup returns (2026-12-08, 2 such findings withdrawn); (2) the JAGUR CSV in the `$$` row's G (header 「ﾎﾞﾃﾞｨ2／ﾎﾞﾃﾞｨ1～14
  定義」), groups of five `name,length,…` — the first is ｷｰ3, then ﾎﾞﾃﾞｨ1… (XJC/03/00 r3 `工程ｺｰﾄﾞ5桁,5,…`); (3) the data
  rows — real values, or placeholders (`(確定次第記載)`, `(工程ｺｰﾄﾞ5桁)`, `KOTEI001`) that confirm nothing. One JOB/ｷｰ1 can
  hold two settings (SJC/AJ r1298 焼成資源工程 ｷｰ2 = 資源ｺｰﾄﾞ / ｷｰ3 = 工程ｺｰﾄﾞ, r1336 設備別項目非表示設定 ｷｰ2 = 00 / ｷｰ3 =
  資源ｺｰﾄﾞ): use the block whose ｷｰ2 and name fit the query's title. Read only the owner's sheet, live
  (`live_dump.py <…\02.共通ｺｰﾄﾞﾏｽﾀ設定値_工程管理.xlsx> <out> --sheets "【SJC】"`); `02.共通ｺｰﾄﾞﾏｽﾀ_使用箇所一覧.xlsx` (last
  updated 2024/04/04) records usage, not meanings.
- **Comparing**, per query after S6's 取得件数 split — 参照ｴﾝﾃｨﾃｨ blocks, 更新条件表 side blocks (取得ﾃｰﾌﾞﾙ名
  `TXJAM008:共通ｺｰﾄﾞﾏｽﾀ`, `共通ｺｰﾄﾞﾏｽﾀ.ｷｰn` col 58, value col 74, and the block's 特記事項) and the prose lookups of a
  ﾁｪｯｸ詳細 (`BG` 「共通ｺｰﾄﾞﾏｽﾀ.ｷｰ3 = 画面.発行枚数」) alike; `A.JOBｺｰﾄﾞ` and `A.ｼﾞｮﾌﾞｺｰﾄﾞ` are both the JOB condition:
  - **length** — only when the meaning row states a fixed length (`5桁`, `(先頭5桁)`, `(5桁)`), or a JAGUR CSV length
    equals the length of every real data value: a CSV length is the column's maximum, and shorter values are right
    (XJC/H6 「保留区分,5」 with data GGV/TTV — passing the 3-character 保留区分 is correct). The value passed must then
    say so: `先頭5桁`, `SUBSTR(…,1,5)`, `(先頭5桁)`, or a `※n` / `※特記事項No.n` that does (resolve it first — `PXJCO161`
    `更新条件表(TXJCM006)` No.22/23 truncate in 特記事項 `[198,57]`/`[211,57]`). 工程ｺｰﾄﾞ is NVARCHAR2(6) (TXJCM006,
    TSJCD107). 02 means what it writes: SJC/AA 00004/00006/00015 are `工程ｺｰﾄﾞ5桁`, 00016 is `工程ｺｰﾄﾞ(6桁)`, 00012 plain
    `工程ｺｰﾄﾞ` (no length, nothing to check). Before grading, list the other lookups of the same JOB/ｷｰ1 (and ｷｰ2 when
    it is a literal) in the books (grep the sheet XML, `xlsx_zip.py` `iter_sheets()`) and look at the data rows;
  - **XJC/H6 保留区分** (my-review-skills チェック観点 「保留区分（共通ｺｰﾄﾞﾏｽﾀ XJC/H6）」, 回答 20261002 No.20) — ｷｰ2 is
    製造ｵｰﾀﾞｰ.加工GRP, and a lookup that **allows ALL** is the finding, 中, whatever 02's data rows show. ALL comes in three
    ways: a `※.該当ﾃﾞｰﾀが存在しない場合、"ALL"で再検索` footnote (`PSJCO201` `画面設計書(GSJC201A)` `[514,28]` ※`[524,4]`; 30
    lookups), ｷｰ2 fixed to `"ALL"` (`PSJCO208` `GSJC208A` `[299,28]`, `PXJCO165` `GXJC165A` `[193,28]`; 9), or a second join on
    `"ALL"` coalesced with the first (`PXJCO906` `GXJC906A` `[314,6]`+`[321,6]`; 2). When the 加工GRP passed is not the
    order's — 17 of the 30 re-search lookups read it from 作業者ﾏｽﾀ joined on `Y.作業者ｺｰﾄﾞ` (`PSJCO201` `[519,6]`) — add to
    the same line, 要確認, that the rule names 製造ｵｰﾀﾞｰ.加工GRP; a 加工GRP from another lot table (移動ﾛｯﾄ, TSJCA504
    作業場移動履歴, TXJCV002 ﾛｯﾄﾄﾚｰｽﾄﾗﾝ) is not reported. A lookup with no ｷｰ2 condition is not reported (チェック観点
    「対象外」, 課題165-172 対応不要: `PXJCO131` (7) `[1058]`, `PXJCO164` (10) `[513]`, `PSJCO207` (3) `[151]`). A lookup that
    passes 加工GRP without ALL is the right form (`PSJCO502` `GSJC502B` `[282,28]`; 26 lookups in 13 programs), even though
    02's H6 data rows hold only ALL in ｷｰ2 (r1641 GGV, r1642 TTV; meaning row r1640 ｷｰ2 = 加工GRP): that is 02 lagging —
    one 「02 未記載」 line in the summary of every book that reads H6, never a finding against the doc. A half-struck `ALL B.加工GRP` (`PSJCO902`
    `GSJC902B` `[95,6]`: only the opening `"` is struck) is 要確認;
  - **ALL-only data rows elsewhere** — a variable ｷｰ2/ｷｰ3 against data rows that hold only `ALL` for that key, with no ALL
    fallback, is 要確認 「02 と設計書のどちらを直すか確認」: 02 does not hold every value yet (回答 20261002 No.20). None
    measured outside H6 (734 JOB/ｷｰ1 in the five 02 files; XJC/B9 ｷｰ3, r413 ALL, is read with the fallback by both
    callers, `PXJCO161` `GXJC161A` `[449,28]`, `PSJCO308` `GSJC308A` `[230,30]`);
  - **ﾎﾞﾃﾞｨ** — every `X.ﾎﾞﾃﾞｨn` read must be a column the definition names, and the 取得項目 name should be the meaning
    at n: report when the item's meaning sits at another n, or when the meaning row and every data row leave n empty;
  - **literal keys** — a literal ｷｰ3 in no data row passes when the data rows hold `ALL` and the block carries the
    fallback (`※.該当ﾃﾞｰﾀが存在しない場合、"ALL"で再検索`); a fixed literal where the meaning is a ﾛｸﾞｲﾝ情報 value
    (事業部ｺｰﾄﾞ written `"101"`) is reported (none measured); a literal ｷｰ2 that selects another setting than the one the
    block's own items and the book's list name is 中 (`PSJCO404` `GSJC404A` (6)作業工程GRP一覧取得 `[537,30]` `"00000"`, while
    its 取得項目 `[531,19]` `SUBSTR(KEY3,4,3)||":"||ﾎﾞﾃﾞｨ1` has 00006's shape — r1563 ｷｰ3 = 対象ｺｰﾄﾞ(3)+作業工程GRP(3) — and
    `PSJCO403` `[765,30]` passes "00006"). Data rows under a 02 note such as 「↓全て値は暫定値」 (SJC/B6/00003 r1523) are
    placeholders: a key missing from them is 要確認 「02 と設計書のどちらを直すか確認」;
  - **existence** — a JOB/ｷｰ1 with no row in any 02 file.
- **Grading.** **高** when the definition states the length, the value is passed whole, and either the data rows are real
  values of that length or another lookup of the same JOB/ｷｰ1 already truncates (this caller is the outlier); say what
  follows — an INNER JOIN that returns nothing, a check skipped through 「取得できない場合"0"」, the ALL row every time.
  **中** when a ﾎﾞﾃﾞｨ read sits off its defined number and the data rows show the value elsewhere, a literal
  contradicts uniform data rows with no fallback, or an XJC/H6 lookup allows ALL. **要確認** when every caller passes the whole value and the data rows are
  placeholders (02 or the docs may be the one to fix), when a variable key meets ALL-only data rows with no fallback (outside
  XJC/H6), when the JOB/ｷｰ1 is not in 02 (name the JOB that has the same
  ｷｰ1/ｷｰ2/ｷｰ3 shape), when the read ﾎﾞﾃﾞｨ is empty in the definition and in every data row (02 may lag the doc), and when
  the program's own 画面ID/ﾌﾟﾛｸﾞﾗﾑID is missing from the data rows with no ALL fallback and no stated default for 0件
  (a block whose 取得できない場合 gives the value that means "no setting" — `PXJCO122` SJC/23 処理無効ﾌﾗｸﾞ `[615,28]`,
  「取得できない場合は"0"」 = 有効 — is designed that way and not reported; a sheet headed with another program's ID is a
  leftover sheet, left out) (register it in 02 or add the
  fallback — `PSJCO502` `更新条件表(TSJCD504)` No.1 `[15,74]` "GSJC502B" on SJC/52, whose only data row r589 is GSJC504A:
  ③ is always 0件 and ※3 never lets TSJCD504 be inserted; `PSJCO501`/`503`/`504` share the shape), and when the
  program's own data row exists but holds a placeholder (SJC/15 r147 `(確定次第記載 ﾛｯﾄｶｰﾄﾞ発行)`: the ALL row r145 is
  never reached). Word a 要確認 that 02 may be the side to fix as 「02 と設計書のどちらを直すか確認」, one line per
  JOB/ｷｰ1. A block whose data rows are all placeholders (SJC/77, r764 `(確定次第記載)` only) is 「02 未記載」 — one line
  per JOB/ｷｰ1 in the summary, not a per-program finding.
- **Examples** (2026-12-07). 高: `PSJCO309` `画面設計書(GSJC309B)` `[292,29]` and `(GSJC309C)` `[286,29]` ①対象工程取得 join
  `A INNER JOIN B` on `B.ｷｰ3 = A.工程ｺｰﾄﾞ` (A = TSJCD107) against SJC/AA/00004 (r1112 `工程ｺｰﾄﾞ5桁`, data r1113-r1124 all
  five digits) — the list is always empty (`PSJCO308` `ﾁｪｯｸ処理設計書(GSJC308A)` `[480,29]` writes `SUBSTR(G1).工程ｺｰﾄﾞ,1,5)`).
  `PSJCB301` `更新条件表(TXJCM006)` No.5 `[84,74]` / No.6 `[97,74]` and `PSJCO308` `更新条件表(TXJCM006)` No.5 `[144,74]` /
  No.6 `[157,74]` pass `①.工程ｺｰﾄﾞ` to SJC/86/10 and /09 (`PSJCO306`/`PSJCO307` `[158,74]` `①.工程ｺｰﾄﾞ(先頭5桁)`).
  `PXJCO163` `ﾁｪｯｸ処理設計書(GXJC163B)` `[493,29]` ｷｰ2 `Y.工程ｺｰﾄﾞ` on SJC/83 (r797 `工程ｺｰﾄﾞ5桁`; ※9 「取得できない場合は"0"」
  skips the check without a word; `PXJCO161` `[1046,28]` and `PSJCO301` `[178,27]` truncate), and ※3 `[291,28]` `"ALL" or
  Y.工程ｺｰﾄﾞ` on XJC/03/00 always ends on ALL. 中: `PSJCO404` `画面設計書(GSJC404A)` (1) `[117,19]` 丸め方法 = ﾎﾞﾃﾞｨ29 and
  `[118,19]` 単価小数桁数 = ﾎﾞﾃﾞｨ30, while SJC/B6/00000 r1389 puts 単価小数桁数 at ﾎﾞﾃﾞｨ29 (col 34), leaves ﾎﾞﾃﾞｨ30 empty in the
  meaning row and every data row and names no 丸め方法 (`PSJCO401` ﾁｪｯｸ `[86,16]`, `PSJCO403` `[140,19]`, `PSJCO405` `[118,17]`
  read ﾎﾞﾃﾞｨ29) — a ﾎﾞﾃﾞｨ off its number takes 中 even though the ﾎﾞﾃﾞｨ read is also empty (the "empty everywhere" 要確認 is for
  an item whose meaning 02 does not name at all; 丸め方法 is that 要確認); (the book's hidden old (2) `[720]`-`[739]` reads the
  same block on an older layout — a 【非表示】 leftover, internal consistency's, not S13's); `PSJCO402` `ﾁｪｯｸ処理設計書(GSJC402A)` `[77,16]` reads 単価小数桁数 from ﾎﾞﾃﾞｨ30 where 02 and
  `PSJCO401` `[86,16]` use ﾎﾞﾃﾞｨ29; `PXJCB134` 機能定義書 `[620,28]` passes ｷｰ3 `"00"` to XJC/I4 (r1675 ｷｰ3 = 言語, data
  r1676-r1678 all "02", no ALL row). 要確認: SJC/69 ｷｰ2 「工程ｺｰﾄﾞ(先頭5桁)」 (r727, placeholder data) passed whole by all
  three callers (`PXJCO161` `GXJC161B` `[1325,29]`, `PXJCO163` `[534,28]`, `PXJCO904` `[497,28]`); `PSJCO307`
  `画面設計書(GSJC307A)` `[177,28]` JOB `"XJC"` 96/00, absent from 02, where SJC/96/00 焼成単位 has the same shape and
  `PSJCO306` `[193,28]` writes "SJC".
- **Not S13:** a truncation where the data rows are five digits (SJA/G2/00, `PSJAO203` `[350,6]`) or the meaning gives no
  length and the siblings agree (SJC/AJ 焼成資源工程, `PSJCO306` `[122,28]`); generic meanings (値/区分/ｺｰﾄﾞ/連番/画面ID/対象
  ｺｰﾄﾞ — 100 name differences, none real); a stale JAGUR CSV that the data rows contradict (XJC/18 `表示順,2` vs
  SAISEI001/再生名1); ﾕｰｻﾞｰｺｰﾄﾞ→作業者ｺｰﾄﾞ (XJC/B9, XJC/12: a writing-rules item); a meaning that names another ﾛｸﾞｲﾝ情報
  field whose values are what the doc passes (SJC/AA/00001 事業部ｺｰﾄﾞ = SC100/SC200/SC300 = ﾛｸﾞｲﾝ情報.部門GRP values —
  `PSJCO201` `画面設計書(GSJC201A)` `[1283,3]`, a note comparing ﾛｸﾞｲﾝ情報.部門GRP＝"SC100"; `PSJCO308` ﾁｪｯｸ `[497,29]`
  Z.部門GRP); screen-ID literals missing from the data rows where the
  block falls back to ALL (17); a gap in a numbered series in 02's meaning row (SJC/B6/00003 r1522 H-N empty — 02's defect,
  not the doc's); an item name that disagrees with its ﾎﾞﾃﾞｨ while the title and use agree with 02 (`PXJCO130` `GXJC130B`
  `[639,6]` 「最大行数」 = ﾎﾞﾃﾞｨ1 初期表示行数 — typo check); one JOB/ｷｰ1 holding two settings, once the right block is taken
  (33; `PSJCO311` SJC/AJ/00 ｷｰ3 = 資源ｺｰﾄﾞ is right against r1336); other tables (`TXJAM008_B`, `FMPHM08_RECEIVER`).
- Measured 2026-12-07 on the 129 PHASE1-3 books: 994 TXJAM008 queries (924 参照ｴﾝﾃｨﾃｨ, 70 更新条件表 取得条件; 47 on
  leftover sheets and 67 without a JOB/ｷｰ1 condition left out), 967 resolved to a 02 block; ｷｰ3 passed 368 times as a
  literal and 386 times as a variable whose meaning 02 states; 1,545 ﾎﾞﾃﾞｨ reads. 204 raw candidates (100 of them name
  differences) gave 8 高 in 4 programs, 3 中 and 15 要確認 lines, plus the XJC/H6 lookups that allow ALL (41 in 24 programs,
  re-measured 2026-12-07 after aligning with 回答 20261002 No.20 — the first version had this backwards, citing
  `PSJCO201`'s ALL 再検索 as the right form and `PSJCO502` as the finding). A fresh run the same day reproduced the
  `PSJCB301` pair and, on `PSJCO502` / `PSJCO201`, gave the SJC/52 要確認 and the SJC/77 「02 未記載」 line above; read
  literally, the first draft's "CSV length" made XJC/H6 a false 高 in both books. Re-run 2026-12-07 after the H6
  correction on `PSJCO505` (ｷｰ2 fixed to ALL at `[356,6]`/`[572,6]`/`[766,6]`/`[956,6]` — one 中 line), `PXJCO122` (ALL
  re-search `[438,28]`/`[465,28]` with 作業者ﾏｽﾀ.加工GRP — 中 + 要確認 in one line) and `PSJCO404` (no H6; the ﾎﾞﾃﾞｨ29/30 and
  "00000" 中 above).

**S14 — developer SQL in BA-CZ that disagrees with the block it implements — 中 when the result set differs, else
要確認.** (my-review-skills チェック観点 「対象外のシート・範囲」: the 詳細設計書 sheets are out, but SQL a developer wrote on
the developer side (BA〜CZ, 2D) of a program sheet is not — 「表の記載との食い違い・条件の抜けなどを指摘する」, 20261019
ユーザー指示 PSJCB315; aligned 2026-12-07.) The SQL is how the developer read the block, so a difference is either a
design gap the developer filled in silently or code that has drifted from the design; both need a decision.
- **What counts.** SELECT/WITH statements (with their `--` comments) in cols 53-104 of a 機能定義書 or 画面設計書 —
  decide by content, not column. Measured 2026-12-07 on the 128 工程管理 PHASE1-3 books: 19 statements, 1,026 cells, 4 books,
  none struck: `PSJCB315` `機能定義書` `[129-294,56]` (one WITH chain for Ⅳ(2)①-⑤); `PSJCO403` `GSJC403A` col 55 (8, headed
  参考SQL — `[252,6]` 「欄外BA～のｻﾝﾌﾟﾙSQLは全て使用する場合を想定したｻﾝﾌﾟﾙ」) and `GSJC403B` `[141-169,55]` (3); `PSJCO404`
  `GSJC404A` (6: `[150-177,55]`, `[222-370,55]`, `[564-608,54]`, `[646-650,54]`, and `[842-917,54]`/`[1158-1183,54]` in the
  hidden rows 711-1413, an old copy of Ⅲ — see the hidden-copy rule below);
  `PSJCO308` `GSJC308A` `[450-455,61]` (old-system SQL on scihb0s/scihb02 — no block to compare; not reported).
- **Not developer SQL** (designer content — the usual rules, S1-S13 included, apply): the 更新条件表 取得条件 panel in
  BB-CY (`PSJCO403` `TSJCD400` `[169,69]` `ROW_NUMBER() OVER(…)` is the designer's); ﾁｪｯｸ処理設計書 ｴﾗｰｺｰﾄﾞ/ﾁｪｯｸ詳細/
  ﾁｪｯｸ補足 (cols 53/59/86; `PSJCO201` `GSJC201B` `[43,59]` 「…作業実績 LEFT JOIN …」 is a sentence); a 参照ｴﾝﾃｨﾃｨ block that
  overflows to the right page (`PSJCO314` `GSJC314A` `[324,57]`, `PSJCO405` `GSJC405A` `[2135,55]`); 画面項目IDs (col 54)
  and memos (`PXJCO161` `[120,54]` `jissekiShoriNyuryokuKbn`). SQL right of col 104 (`PSJCO403` `更新条件表(TSJCD400)`
  cols 106/175, ~470 cells) is the revision margin — out of scope, as is the 画面設計書 Ⅴ physical-name column (BF/BG).
- **How to compare**, one statement at a time: (1) pair it with its block by header comment (`-- (5)`, `-- (8)-①`), CTE
  name or the rows beside it (`PSJCB315`: `t2_1` = ① `[129-187]`, `t2_3` = ② `[189-220]`, `t2_4` = ④ `[241-293]`, the final
  SELECT = ⑤); (2) translate physical names through the layout (項目ID col 12 → 項目名 col 3, step 3's precedence; strip a
  `HAYA_` prefix); (3) compare tables, join type and keys, each 取得項目's source column, every 検索条件 row (present on both
  sides, same operator, same AND/OR grouping), CONNECT BY/PRIOR terms and UNION branches, the outer ORDER BY against ｿｰﾄ順
  (an ORDER BY inside a CTE does not order the result), MAX/GROUP BY grain against 取得件数; (4) cite both cells and say
  which side is behind only when the book shows it (a revision memo or NCRN on one side: `PSJCB315` `[259,17]`
  `A.作業開始時刻`, changed by NCRN-9903, vs SQL `[205,56]` `A.SAGYO_KAISHI_DATE`) — otherwise 「設計書と SQL のどちらが正しいか
  確認」. The SQL's own `※n` notes (`PSJCB315` `[133,56]` `← B.生産数 ※2`) have no explanation in the book; quote them.
- **Grouping and overlap.** One line per statement and kind of difference — the twelve `A.条件用…` items that the SQL
  replaces with NULL (`PSJCO404` (5-1) `[347,19]`-`[358,19]` vs `[244,55]`-`[249,55]`) are one line, not twelve. When the
  designer cell names a column the layout does not have (step 4 reports it) and the SQL reads NULL or a constant there, add
  the SQL cell to step 4's line instead of an S14 line. When both the SQL and its block sit in hidden rows of an old copy
  whose current version is visible (`PSJCO404` rows 711-1413), do not compare them item by item: one 【非表示】 要確認 line
  — old SQL and block left — and leave the leftover itself to `design-doc-internal-consistency`.
- **中** — a condition, join, CONNECT BY term or UNION branch the design has and the SQL lacks (`PSJCB315` ② `[207]` `PRIOR A.親管理No =
  A.子管理No` missing from `[189-192,56]`; ② UNION `[210-220]` missing from t2_3); a different join type (⑤ `[346]` A LEFT
  JOIN B vs `[292,56]` `inner join t2_4 b`); an item read from another column (① `[142,17]` `B.生産計上数` vs `[133,56]`
  `B.JCZ_SEISAN_SU` = 生産数) or from a LEFT-joined alias (`PSJCO403` (5-2) `[467]`-`[471]` A. vs `[327,55]` T3.); a
  different AND/OR grouping (`PSJCO403` (5-2) `[508]`-`[511]` `( … IS NULL / … IS NULL )` and `( … = … || "%" / … )` with
  no OR, vs `[450,55]` `((T3.IRAISAKI_KAKOBUMON IS NULL) OR (… LIKE '%'))` — here the SQL shows the intent and the
  design rows are the ones to fix); a 取得項目 missing from the SELECT (④ `[252,17]` 作業時刻, only in the ORDER BY); a
  missing outer ORDER BY (⑤ `[350-353]`) or a wrong one (`PSJCO403` (9-3) `[1119,55]` `ORDER BY IRAIMOTO ,IRAIMOTO` vs
  ｿｰﾄ順 `[1087]`/`[1088]`). A join or condition found **only in the SQL** is 中 when the book's own text supports it (the
  design is the side to fix — `PSJCO404` `[216,7]` 「未出荷割り当て中ﾃﾞｰﾀの取得」 vs the SQL's `LEFT JOIN HAYA_TSJCD403 T3`
  `[292-304,55]`, absent from (5-2)), else 要確認.
- **要確認** — the design side is under-specified (an alias used with no 結合条件 row: `PSJCO403` (18) H at `[1332,19]`,
  while the SQL joins A6M `[1358-1361]`; a ※ that hands the condition to the program); the SQL has a condition the design
  lacks and either could be right (`PSJCO403` (5-1) `[310,55]` `T3.TAISHO_GRP = '02'`); the difference depends on data
  (MAX(SEQ) correlated on `JIGYOBU_CD` `[182,55]` while the outer key is 事業所ｺｰﾄﾞ); a column the SQL reads is not in
  the layout (`[424,55]` `TAISHO_CD` on TSJCM410 — step 4 does not read SQL, so say it here). A block whose own rows an
  S-rule already reports (S7 on `PSJCO403` (18) `[1410]`/`[1411]`): add the SQL cell to that line, do not count it twice.
- **Not findings:** test literals and dates (`PSJCB315` `[174,56]` `to_date('2017/09/15',…)`, `'SC100'`, `'00'`);
  `= ''` / `LIKE '%'` placeholders for a ※ dynamic condition (24 cells in `PSJCO403`/`PSJCO404` — `[252,6]` says the sample
  assumes every condition is used); extra technical columns (`LEVEL AS KAISO`, COMPANYCODE/DEPTGRP); alias letters that
  differ (design C = SQL B); stale or misnumbered SQL comments (`[131,56]` `← B.出荷日時 ※1`); equivalent forms
  (`Z.会社ｺｰﾄﾞ` vs `M8.COMPANYCODE`); a
  designer ※ note that is program logic (`PSJCB315` `[293]` 「最後に取得した1件のみを使用する」); spelling of physical
  names (TOGESU/TOGETSU); debug values (`'SQL1'`/`'SQL2'` against the design's ※ ﾃﾞﾊﾞｯｸﾞ用 `"SQL0/2/3"`); literals left
  from the copy source (`PSJCO404`'s SQL keeps `PSJCO403`'s `'100'`, `'10001%'`); the `HAYA_` prefix (step 3 mentions it
  once). Do not run S1-S13 on developer SQL: in the trial none fired (it writes `IS NULL` 10 times,
  never `= NULL`; its 24 `= ''` are the placeholders above). Its wording is not proofread (`design-doc-typo-check`).
- Trial 2026-12-07: `PSJCB315` 9 中 (the ② CONNECT BY term and UNION branch, ③ unimplemented with ④'s condition 3
  commented out `[240,56]`/`[241,56]`, ① 基板出荷数, ④ 作業開始/終了時刻 behind NCRN-9903 and 作業時刻 not selected, ⑤ join
  type, COALESCE items `[319]`-`[323]` (NCRN-9899) vs duplicated A./B. columns, ⑤ ｿｰﾄ順); `PSJCO403` 9 中 + 4 要確認.
  Validation run the same day on `PSJCO404` (not used to write the rule): ~20 lines on the four visible statements once
  grouped — e.g. (3) `[168,26]` `IN … || "%"` vs `[176,55]` `LIKE`, 依頼元 join `[178,30]`/`[179,30]` vs `[164,55]`/`[165,55]`,
  ｿｰﾄ順 17 `[304,8]` HITした工程ｺｰﾄﾞ長 DESC missing from `[369-370,55]` (the 先頭1件 picks another 単価), (9) C/D joins
  `[594,30]`-`[601,30]` vs `[587,54]`-`[597,54]`; (10) agrees. Other books with no developer SQL get no S14 line.

### 8. Reporting

**Every cell coordinate quoted in this file is from one dated snapshot of a live workbook and drifts
as rows are inserted and deleted** — the `PXJCO128` examples in step 5 and in `txjam100.md` are the 2026/9/14
version, and the Ⅴ rows had already moved by one since the previous REV. Resolve columns by header
label and items by 画面項目名; treat every `[row,col]` here as illustration, never as an anchor to
match on.

The output goes to the designer who owns the doc, not into your own working notes — report only
what they'd actually need to act on. Write in the user's language.

For each real finding (exact miss, 桁数 mismatch, suspicious cross-reference, redundant code+name
persistence, or a likely-rename worth a second look): name the table and column, cite the design-doc
sheet/cell where it's referenced with a clickable `[filename](relative/path)` link, and state plainly
what's wrong (no such column exists / the screen declares 桁数=N against a column of M / a different
table has the matching column under another name / both the code and its master-derived name are
being persisted when only the code should be). Order by confidence — exact misses, 桁数 mismatches,
suspicious cross-references, and redundant code+name pairs first, likely-renames after, clearly
labeled as lower-confidence judgment calls rather than confirmed defects.

An S-finding (step 7) carries its evidence: the unique key and the fixed columns for S2/S4/S8/S9/S12, the join label
for S3/S9, the resolved footnote and the 07 group for S5, the condition rows (and the pair's other half) for S7, the layout's TIMESTAMP column for S10, the group row
for S11, the 02 file, sheet, row and cell of the meaning (and a data row, and the sibling lookup that truncates) for S13,
the designer cell and the SQL cell side by side (and the revision memo/NCRN when one side is shown to be behind) for S14.
S1, S6 and the 先頭 sentence (S8) are one line per sheet listing every cell.

A 桁数 finding carries its own evidence: give both numbers and both sources (`画面桁数=30` /
`TXJAM023 工程名 NVARCHAR2(60)`), say which way it fails (truncation on entry/display, or overflow at
save), and include the sibling sweep from step 5 showing what the other items in the same 領域 do.

Omit entirely: tables that checked out clean (don't list "table X: OK"), a running tally of how many
tables/columns were checked, and narration of your own process (which files you dumped, which
folders you searched). The one exception worth a one-line mention: a table whose design file
couldn't be found in the specified folder at all — that's a real coverage gap the designer should
know about, not a process detail.
