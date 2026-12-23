# Check 19 — read only when the program relates to an XJC_ common process

(`design-doc-internal-consistency/SKILL.md` check 19 says when. "Check n" below means that file's checks.)

19. **XJC_ｼｽﾃﾑ共通設計書 の共通処理との照合** (my-review-skills 「共通処理との照合」; adopted 2026-10-29, measured the same
    day on the 121 工程管理 PHASE1-3 books; validated on `PXJCO128` and `PSJCO201`). The eight common processes of
    `01_Doc\08_機能定義書\11_工程管理\XJC_ｼｽﾃﾑ共通設計書.xlsx` — 前後工程設定 (SXJCB902), 着手完了判断 (903), 加工期限ﾁｪｯｸ (909),
    ﾛｯﾄ停止ﾁｪｯｸ (907), QA判定 (908), 実績表項目設定 (911), 個数計算 (905), 製造ﾛｯﾄNo自動採番 (912, with its four
    `ﾁｪｯｸ処理設計書(製造ﾛｯﾄNo自動採番_*)` sheets) — are the callee. The program under review always gets the finding: never
    XJC_ itself (it is a reference file), and never a 共通ｺｰﾄﾞﾏｽﾀ key a process looks up by program ID (master data, not in
    the docs — a condition that depends on such a key, e.g. 製造ﾛｯﾄNo自動採番's ﾁｪｯｸﾊﾟﾀｰﾝ `[122]`, is read from the process's
    own usage notes (row `[140]`: `[140,7]` "1"(全ﾁｪｯｸ) for `[140,40]` ﾛｯﾄｶｰﾄﾞ発行) or left 未確認).
    - **Which processes to read — the relation index.** Your prompt names it (built by the orchestrator with
      `python _shared/scripts/build_relation_index.py <...\01_Doc\08_機能定義書\11_工程管理> <out.json>`, ~50 s, `--check`
      for freshness; standalone, build it yourself). Read `programs[<PID>]` only; **no relation → skip this check** (78 of
      121 books). Use only `calls` and `data` whose `state` is `visible`: a hit on, or a 更新条件表 that is, a hidden sheet (`×ﾁｪｯｸ処理設計書`/`×画面設計書` — 18 on
      `PSJCO201`) belongs to the leftover-sheet line (`agent-guide.md`), not to this check. A program relates by **呼び出し**
      when a live cell holds 共通設計 and the process name, in 「」 or after `.` (`kind` `A`) or bare (`A'`), the 利用一覧 旧名称
      「ﾛｯﾄ停止」 with 共通設計 (`A2` — the sheet is now `ﾛｯﾄ停止ﾁｪｯｸ`; 9 books), `(<name>)` (`B`), or a message code only that
      process defines (`kind` `E <code>` — `XJC-100037` for ﾛｯﾄ停止ﾁｪｯｸ, `SJC-000107/108/117` and `SJC-1000xx` for
      製造ﾛｯﾄNo自動採番, the 実績表項目設定 codes; the `XJZ-` system messages are excluded). The IDs `SXJCB90x` are never written
      in a body (0 hits); a bare name without 共通設計 (`D`, 558 cells) is not a relation, though it helps find the screen
      event that receives a return value. It relates by **データ** when one of its `更新条件表(<ID>)` tables is named by exactly
      one process (`data`; 22 such tables — TXJCM501/TSJAM801 → ﾛｯﾄ停止ﾁｪｯｸ, TXJCD204… → QA判定, TXJCD404/407, TXJCA404/407,
      TXJCV404/407, TXJAM063-067 → 実績表項目設定, TXJCM004/TSJCM005 → 製造ﾛｯﾄNo自動採番, TXJAM026 → 加工期限ﾁｪｯｸ); tables
      named by two or more processes (TXJCM006 — 29 writers —, TXJCM007, TXJCM008, TXJCM003, TXJCD318, TXJCD104, TXJAM008 …,
      `data_shared`) are not a relation. 43 books relate on visible sheets (44 counting `PXJAO233`, related only through a hidden sheet; 20 to one process, 10 to two, 8 to three, 6 to four or more —
      `PXJCO161`, `PSJCO308` to six). `共通機能利用一覧` is a hidden sheet keyed by JAGUR-era program names — the index uses it
      only for the 旧名称 alias. `callers_listed` holds each process's 呼出元 program IDs and `※呼出なし`, not the events — read
      the timing from the process sheet.
    - **Where to read in XJC_.** Every process sheet: `[4,10]` own ID; Ⅰ-1 目的 and **呼出元** list (program ID col 5, name
      col 10, timing col 20 — `[画面ID]イベント`; `製造ﾛｯﾄNo自動採番` `[14]`-`[47]` per 処理区分 "1"/"2"/"3" with the 設定先 and
      `※呼出なし` in col 10; a row with a 「削除」 margin memo but live text — `ﾛｯﾄ停止ﾁｪｯｸ` `[123]` PXJCO902 — is still listed);
      Ⅰ-2 **引数** and **戻り値** tables. **Find every column by its header label, never by number** — they differ per process:
      the name column is ﾊﾟﾗﾒｰﾀ (col 7) on most sheets but 名前 on QA判定 (col 5) and 実績表項目設定 (col 7); 内容/値 are col 17/38
      on most sheets, col 15/27 on 製造ﾛｯﾄNo自動採番 (whose per-処理区分 ○/※n sit in cols 37/42/47, `[56]`-`[70]`) and col 14 on
      QA判定; ﾛｯﾄ停止ﾁｪｯｸ heads the text 説明; the omission column is 「省略可/不可」 (col 41) on QA判定 `[28]` and 省略時 (不可/空白,
      col 41, no 値 column) on 実績表項目設定 `[30]`; 個数計算 has no argument table. Ⅱ data blocks follow a 画面設計書 Ⅲ (参照ｴﾝﾃｨﾃｨ col 12/14, 検索条件 left col 6,
      operator col 24, right col 28, OR/brackets col 46, ※ col 48) with exceptions — 製造ﾛｯﾄNo自動採番's nested blocks
      (`[341]`-`[345]`) use col 11/29/33, 実績表項目設定's 参照ｴﾝﾃｨﾃｨ col 13/15. Judgments are prose in col 7 followed by a
      return-value table (`加工期限ﾁｪｯｸ` `[381,7]`). The 製造ﾛｯﾄNo自動採番 checks live on the `ﾁｪｯｸ処理設計書(製造ﾛｯﾄNo自動採番_*)`
      sheets in the program-side column layout (message code col 53), and `補足)製造ﾛｯﾄNo自動採番_呼出元動作` describes the
      caller's side. Dump just the sheets you need with `live_dump.py <XJC_> <out> --sheets "^<process>"`.
    - **a. 呼び出し — the call against Ⅰ-1/Ⅰ-2.** (1) **Timing:** the caller's event is one the 呼出元 list gives for this
      program. A program the list marks `※呼出なし` that calls — 要確認 (`PXJCO124` `ﾁｪｯｸ処理設計書(GXJC124A)` `[107,59]`/`[151,59]`
      vs XJC_ `製造ﾛｯﾄNo自動採番` `[30,5]`/`[31,10]`); a caller absent from the list — one 要確認 line on the program, never per cell
      (着手完了判断 lists only PXJCO161 while `PSJCO307`/`PSJCO308` call it; 実績表項目設定 omits PSJCO306-309; 前後工程設定 omits
      PSJCO204/SXJCB121; QA判定 omits PSJCO205/PXJCO123/PXJCO904). (2) **Arguments:** split the caller's 「・<name>：<value>」
      lines (ﾁｪｯｸ処理設計書 col 59 under 「XJC_ｼｽﾃﾑ共通設計書「…」の引数」, or a `以下ﾊﾟﾗﾒｰﾀを引数とする` block) and match names to
      the process's ﾊﾟﾗﾒｰﾀ column, with check 18 (ii)'s severities: a name the process does not define (a rename included) —
      中 (`PSJCO201` `[164,59]` 「前管理No」 vs XJC_ `[65,7]` 「前工程管理No」 — its five sibling call cells `[62]`/`[65]`/`[103]`/
      `[106]`/`[161]` use the right name; the row's margin memo `[165,151]` NCRN-9763 「引数名を変更」 makes it also a check 16
      case — report it once, here); order 低 (`[164,59]` puts 行番号 before 処置指示前管理No, XJC_ `[68,7]`/`[69,7]` the reverse);
      a required argument passed as 「-」 — 中, reading a `※n` condition on the requirement first (製造ﾛｯﾄNo自動採番 ※2
      前工程管理No 「ﾁｪｯｸﾊﾟﾀｰﾝ="1"の場合のみ必須」: `PSJCO201`'s 前工程 calls `[62]`/`[103]`/`[161]` pass 「-」 and a 前工程 lot
      has no previous lot — fine), as check 18 (ii) does with 省略時 `※n`. The value sources (`ﾛｸﾞｲﾝ情報.`, `画面.G1.…(後)`,
      fixed `"000"`/`"0000"`) are read for sense, not scanned. (3) **Return values:** within the same event the caller says
      what it does with the return values it **relies on** — not every one the process defines (ﾛｯﾄ停止ﾁｪｯｸ returns five and
      callers use only ｴﾗｰﾒｯｾｰｼﾞ; that is fine): 製造ﾛｯﾄNo自動採番's 製造ﾛｯﾄNo is set somewhere (`PSJCO201` `画面設計書(GSJC201A)`
      `[705,24]`-`[707,24]` 「採番後の製造ﾛｯﾄNoをG2/G3.製造ﾛｯﾄNoにｾｯﾄ」), its ｴﾗｰ and 警告 outcomes (2-1 `[960]`, 2-2 `[974]`-`[976]`
      — not in the 戻り値 table `[79]`) both have a row; ﾛｯﾄ停止ﾁｪｯｸ's 「戻り値「ｴﾗｰﾒｯｾｰｼﾞ」に値が設定されている場合ｴﾗｰ」 is
      written. Missing — 要確認. Caller-side duties the process states: 製造ﾛｯﾄNo自動採番 `[966]`-`[969]` ※4/※5 (項目・行番号 set
      by the caller). ﾛｯﾄ停止ﾁｪｯｸ `[983]`-`[985]` ※1 asks the caller's ﾁｪｯｸ項目 to name the field to highlight; most callers
      write a heading such as 「ﾛｯﾄ停止(前工程)」 (`PSJCO201` `[32,3]`/`[58,3]`/`[59,3]`; about 12 of the 55 corpus rows name
      管理No/製造ｵｰﾀﾞｰNo) — report only a row that uses two lot fields with nothing saying which to highlight, as 低, once per
      book. (4) **Duplicated checks:** a message code of the process in the caller's own ﾁｪｯｸ row whose row text does not
      name 共通設計 — 要確認, the same message may appear twice (`PSJCO203` `ﾁｪｯｸ処理設計書(GSJC203A)` `[62,53]`/`[63,53]` reuse
      `SJC-100025` of `ﾁｪｯｸ処理設計書(製造ﾛｯﾄNo自動採番_SMD)` `[38,53]`/`[42,53]`/`[49,53]` for its own 8桁目 L/R and W/E checks); a
      process's code used for something else — 中 (`PSJCO206` `画面設計書(GSJC206A)` `[130,13]`, `[137,13]`, `[178,13]`,
      `[184,13]`, `[190,13]`, `[196,13]` use `XJC-100037` — XJC_ `[980,8]`, the ﾛｯﾄ停止 error — as a log-line format; only the
      `E` relation finds it). The 19 books citing `XJC-100037` in a ﾛｯﾄ停止 row are fine: every such row names 共通設計.
    - **b. データ — what the program writes against what the process's 検索条件 expects.** First compare operations: the
      process's own Ⅰ-3/Ⅰ-4 入出力定義 says how it uses the table (実績表項目設定 `[58]`-`[72]` has CRUD — TXJCA404 is C only
      there); when the program only DELETEs rows, INSERTs history, or UPDATEs counts the process never reads, there is
      nothing to compare — one line 「データ関係あり、照合対象なし」 at most (`PSJCO201`'s TXJCA404/TXJCD404/TXJCM004). Otherwise
      read the process blocks that name the table against the program's `更新条件表(<ID>)` value column and ※ notes: 区分
      constants (`PXJCO128` 停止区分 "1"-"9","A"-"D" written at `更新条件表(TXJCM501)` `[27,18]` with names `画面設計書(GXJC128B)`
      `[521,26]` = XJC_ `ﾛｯﾄ停止ﾁｪｯｸ` "1" `[269,28]` … "A" `[706,28]`, "B" `[748]`/`[775]`, "C" `[820]`, "D" `[892]`; 即停止ﾌﾗｸﾞ `[50,2]` =
      `[274,28]`/`[275,28]`); the NULL-vs-空白 convention the process relies on (`(A.層No = Y.層No OR A.層No IS NULL)` `[267]`/`[268]`
      needs NULL — `[84,2]` ※3 「セット時のみ更新」 gives it; `COALESCE(A.処置指示No2/3,"0")` `[660,6]`-`[662,6]` and
      `A.処置指示No2 = B.処置指示No` `[708]`-`[710]` need NULL for an empty 処置指示No2/3, which Ⅴ's 初期値 「新規:空白」 (`GXJC128B` `[530,36]`/`[532,36]`) supplies — 「空白」 as
      a value is NULL (my-review-skills 回答 20261023 PSJCO304 No.108), so not a finding; raise the point only when the program
      writes a non-NULL empty value (`""`, `"0"`, a space) where the process tests NULL); the join key (汎用工程GRP 利用機能ID `"PXJCO128"` XJC_
      `[280,28]` = `画面設計書(GXJC128C)` `[241,28]`); and that every column the process reads is written (QA判定 `[100,18]`-
      `[105,18]` ↔ `SXJCB122` `更新条件表(TXJCD204)` `[28]`-`[31]` — all carried; `[29,18]` 「②.判定結果」 names a column TXJCD204
      does not have, 低 — `xlsx-db-column-check`'s if it is in the run). **Re-implemented judgments:** wherever the program
      repeats the process's selection — every such block, e.g. `PXJCO128` 「停止対象ﾛｯﾄ一覧」 `画面設計書(GXJC128C)` `[102]`-
      `[124]` **and** (5)対象ﾛｯﾄ数取得 `画面設計書(GXJC128B)` `[300]`-`[340]` — align condition by condition: =/LIKE per 停止区分
      (`[112,24]` 製造ﾛｯﾄNo LIKE = XJC_ `[454,24]`/`[822,24]`; the ※8/※9 notes `[176,4]`/`[178,4]` belong to KC品名 `[105,24]` and
      品目ｺｰﾄﾞ `[107,24]` only), which side carries COALESCE (`GXJC128C` `[115,6]`-`[117,6]` and `GXJC128B` `[327,6]`-`[329,6]` put it
      on the lot, XJC_ `[660,6]`-`[662,6]` on the stop record — for a lot whose 処置指示No is NULL the two disagree: 要確認, both
      blocks in one line), AND vs OR where a check makes them equal (停止工程/停止工程GRP AND in `GXJC128C` `[123]`/`[124]` vs OR
      in XJC_, but `ﾁｪｯｸ処理設計書(GXJC128B)` `[52,14]` forbids both — skip), date vs datetime (解除日 <= ｼｽﾃﾑ日付
      `ﾁｪｯｸ処理設計書(GXJC128A)` `[55,59]` vs 解除日 > ｼｽﾃﾑ日時 `[273]` — equal, skip). Quote both cells in every finding.
    - **Not findings:** a caller-only switch the process does not know (`PSJCO504` 共通ｺｰﾄﾞ SJC/23/"GSJC504A" `[96]`-`[109]`);
      a caller-owned check the process only mentions as 「既存機能仕様変更」 (`PSJCO201` `[100,53]` SJC-000120 vs
      `補足)製造ﾛｯﾄNo自動採番_概要` `[73,10]`); a pointer to the 旧名称 「ﾛｯﾄ停止」ｼｰﾄ (the 利用一覧 still lists the 旧名称; check 4b skips it as a delegation too); the
      typo 「ﾛｸﾞｲﾝ情報.事業府ｺｰﾄﾞ」 in a call (`PSJCO201` `[62,59]`… — `design-doc-typo-check`'s); a 共通ｺｰﾄﾞﾏｽﾀ key by
      program ID; tables in `data_shared`; return values the caller does not rely on. Validated 2026-10-29: `PXJCO128` 3
      要確認 (処置指示No2/3 NULL, COALESCE side in GXJC128C and GXJC128B — 0 since 空白 = NULL, re-run 2026-11-11), `PSJCO201` 1 中 (rename) + 1 低 (order), `PSJCO504` 0.
      Cost: a 呼び出し reads one 引数表 (≤ 15 rows) and one event block (~10 min on PSJCO201); a データ comparison reads every
      block naming the table (ﾛｯﾄ停止ﾁｪｯｸ has 14 for TXJCM501, ~30 min on PXJCO128).
