# S14 — read only when the book holds developer SQL

(`xlsx-db-column-check/SKILL.md` step 7 says when; "step n" and S1-S13 below are that file's.)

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
