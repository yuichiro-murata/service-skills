---
name: design-doc-writing-rules
description: Check a design-doc workbook against the self-check workbook's (XXXXX000_ｾﾙﾌﾁｪｯｸ用.xlsx) writing rules: Ⅴ per-item rules (upper-case note on code inputs, button IDs (共通 XJZ/SJZ 9xxx first, else the WG's 9xxx), 選択 = □, No = ZZ9/1から連番/XJZ0425, TextBox/TextArea carry 桁数 and 入力可文字種, 入力可文字種 consistent across screens, zoom buttons 表示 Z + Ⅳ参照), 項番 gaps/duplicates, 取得件数 at the end of each 画面表示仕様 block, the standard ﾚｽﾎﾟﾝｽ wording, screen names followed by their 画面ID, and 画面表示仕様 search conditions (LIKE needs a match mode, 名称 searches 部分一致, code searches 前方一致 — `=` on a code input reported) and join order (INNER before LEFT), zoom names/IDs vs the ledger, other programs' names vs their file names, the 工程管理 order of quantity/lot/sort items, and leftover placeholders (`？`, `XXX` IDs), renamed terms and ﾕｰｻﾞｰID→作業者ｺｰﾄﾞ. How a doc is written, not cross-references (design-doc-internal-consistency) or ID numbering (naming-standard-compliance). Use when the user asks for 記述ルール/セルフチェック観点 compliance. For a full REV without named checks the entry point is `rev-program-review`; run this standalone only when selected there or asked for by name. Also W7 (zoom names/IDs vs 03.ｽﾞｰﾑ管理台帳), W8 (other programs' names = their 機能定義書 file names) and W11 (明細 items named 項目(1-N), never the marker on 表示). Also W12 (two blank rows before each major heading), W13/W14 (change-marking hygiene: struck rows with no margin memo at all, changed text not in the author's colour — 低, never listed in a follow-up), W15 (no message on the 画面ｸﾘｱﾎﾞﾀﾝ), W16 (no focus move after a zoom, unless the screen needs one) and W17 (disabled items' names black in the Ⅰ picture), with `_shared/scripts/marking_scan.py` for W12-W14. Also W18 (accordion headings carry a TAB number: the list screen's top 検索条件 last, others top-down right before their items — 工程管理共通ﾙｰﾙ 21), `_shared/scripts/accordion_tab_scan.py`).
---

# design-doc-writing-rules

Checks the writing rules that the self-check workbook
`01_Doc\08_機能定義書\11_工程管理\XXXXX000_ｾﾙﾌﾁｪｯｸ用.xlsx` (sheet `レビュー観点` and the call-outs on its
sample sheets) adds on top of the 05 checklist. These rules look at one row or one list at a time —
they ask "is this written the way the project writes it", not "does X here agree with Y there"
(`design-doc-internal-consistency`) and not "does this ID follow 各ID採番" (`naming-standard-compliance`).
They were split out of those two skills so each agent stays focused; the rule text below is moved
verbatim, and every threshold was calibrated on the 工程管理 `PHASE1`-`PHASE3` corpus as stated in each
section.

## Environment

**Read `_shared/agent-guide.md` first** — scope selection, environment, the live dump (W2 needs
`_DELETED_DIGEST.txt`), reporting conventions. W5 uses the all-WG screen-name list: use the one your
prompt names, and build it yourself (see W5) when none was handed to you. W7 and W8 use the zoom list and
the program-name list the same way. Hidden rows and columns of a live sheet (`_HIDDEN.txt`) are read like the
rest: a W1-W18 finding there is reported with 【非表示】 (this check owns hidden Ⅴ rows, `agent-guide.md`); a
whole hidden leftover sheet is not this check's.

## Checks

### W1 — Ⅴ．画面項目定義 per-item rules (formerly design-doc-internal-consistency check 8)


These come from `01_Doc\08_機能定義書\11_工程管理\XXXXX000_ｾﾙﾌﾁｪｯｸ用.xlsx` (sheet `レビュー観点`
No.43/44/48/49 and the call-outs on its `画面設計書(GXJA802A)` sample), not from the 05 checklist.
They look at one row at a time, so they are cheap — but every threshold below was
calibrated on 2026-09-30 against 200 `画面設計書(*)` sheets / 10,321 Ⅴ rows in the 工程管理
`PHASE1`-`PHASE3` workbooks, because the literal rule text over-fires on this corpus in each case.
Re-derive every verdict from the dump; the counts and examples are one snapshot.

**Parse Ⅴ by header label, per area.** Ⅴ is split into areas (`共通`, `G1)検索条件領域`, …) whose
titles sit in col 3; each area has its own header row. Locate columns by normalised label
(strip whitespace/newlines — the headers read `入力可⏎文字種` and `説明/⏎表示時参照ﾃｰﾌﾞﾙ`): `画面項目名`,
`表示`, `属性`, `TAB`, `桁数`, `表示形式`, `入力可文字種` (some sheets: `入力可`), `必須`, `初期値`, `説明`,
`画面項目ID` (commonly cols 5/11/17/21/23/25/30/33/35/43/54 — resolve by label, never by these).
Item rows are those whose No. (col 3) is a number. Strip a leading full-width space before
comparing an ID (the self-check sample itself has `　XJA0130`). Re-resolve the columns at every header
row — they shift by one within a sheet (`PXJCO161` `GXJC161B` `[2492]`: 属性 col 18, 説明 col 43).
**Ⅴ ends at the `Ⅵ．` heading** in col 2 (`Ⅵ.` with a half-width dot occurs too, as does `Ⅴ.`):
Ⅵ．画面項目制御・出力仕様 repeats Ⅴ's area titles and numbered rows (No. col 3, 画面項目 col 5), so a
parser that keeps the last Ⅴ header past `Ⅵ．` reads its ○/× grid as Ⅴ items and gives false W1b/W1e hits.

**W1a — 小文字→大文字変換の記載 (レビュー観点 No.43; my-review-skills チェック観点 「大文字変換」 and 項目定義.md,
課題1577・1595・1597・1598, 回答 20261005; aligned 2026-12-07).** For a typed **input** item (`TextBox`, `TextArea` — not
`ComboBox`, whose value is picked, nor `Label`/`ReadOnly`/`Hidden`/`LinkLabel`), normalize the 画面項目名: drop spaces,
`※n`, a physical-name suffix (`(02_SHIKAKARI_KOTEI_CD)`), `(FROM)`/`(TO)`/`(開始)`/`(終了)`/`(1-N)`, `(変更前)`/`(変更後)`/
`(前工程)`/`(後工程)`/`(実績表示)`/`(直行n)` and a trailing digit. Look it up in 項目定義.md
(`my-review-skills/unicorn/review_rules/項目定義.md`, columns 項目名 / 同じ扱いの項目名 / … / 大文字変換 / 画面項目ID / 備考):
by 画面項目ID first when the ID sits on one row only, else by name or 同じ扱いの項目名. The item is a **target** when the
name is `管理No` / `在庫No` / `作業者ｺｰﾄﾞ` / `作業場ｺｰﾄﾞ` / `品目ｺｰﾄﾞ` / `工程ｺｰﾄﾞ` / `資源ｺｰﾄﾞ` / `ﾃｰﾌﾟﾛｯﾄNo` / `KC品名` **or**
項目定義.md marks it 大文字変換「する」 — which covers the items that hold a 作業者ｺｰﾄﾞ (`発行作業者ｺｰﾄﾞ`, `ﾛｯﾄ停止指示者`,
`停止者`, `解除者`, `DB更新者ｺｰﾄﾞ` …) or a 工程ｺｰﾄﾞ (`仕掛工程ｺｰﾄﾞ`, `前工程ｺｰﾄﾞ`, `指示工程`, `停止工程`, `再生先工程ｺｰﾄﾞ` … —
even when its 文字種 is 半英数記号) and the work-place aliases (`送付元作業場ｺｰﾄﾞ`, `移動元/移動先作業場ｺｰﾄﾞ` …). A target
must carry `大文字` in some live cell of its row inside the form (cols < 100 — not the revision margin) — the house wording
is `値入力時：小文字ｱﾙﾌｧﾍﾞｯﾄを大文字に変換`; `ﾛｽﾄﾌｫｰｶｽ時：…`, a half-width colon or a `・`/`①` prefix are the same rule;
search the whole row, not only 説明 (`PXJAO701` `GXJA701B` keeps 説明 in col 46, `[1354,46]`). A missing note is **中**,
分類 記載ルール, 根拠 観点43 / 項目定義.md (my-review: 「一致しない → 中」). Measured 2026-12-07 on the 129 工程管理 books:
390 of 405 target TextBox/TextArea items comply; the 15 that don't — `PSJAO205` `GSJA205A` `[164,43]` KC品名 (its 品目ｺｰﾄﾞ
`[163,43]` has the note), `GSJA205B` `[117,43]`, `GSJA205C` `[121,43]`; `PSJAO241` `GSJA241B-規格情報` `[1287,43]`/
`[1288,43]`; `PSJAO401` `GSJA401F` `[783,43]` 工程ｺｰﾄﾞ(1-N) (the same ID has it at `[880,43]` and `GSJA401B` `[1162,43]`);
`PSJCO302` `GSJC302A` `[596,43]` ﾃｰﾌﾟﾛｯﾄNo; `PSJCO308` `GSJC308A` `[1229,43]`; `PSJCOA09` `GSJCA09B` `[150,43]`/`[153,43]`;
`PXJCO129` `GXJC129A` `[637,43]`; `PXJCO313` `GXJC313A` `[596,43]`; `PXJCO906` `GXJC906B` `[752,43]`/`[1015,43]`. (The two
target ComboBoxes, `PSJAO401` `GSJA401B` `[1108]`/`[1258]` 工程ｺｰﾄﾞ, are not judged.)
- **A note on an item 項目定義.md marks 「しない」** (my-review: 「対象外の項目には書かない」) — **中**, citing 項目定義.md
  (`層No`: `PSJCO401` `[299]`/`[326]`; `製造ｵｰﾀﾞｰNo`: `PSJCO403` `GSJC403A` `[1919,43]`; `汎用工程GRP`: 「大文字変換は不要」,
  課題1597). **要確認** instead when that row's 備考 says the books are split on it (「…は大文字変換の記載あり（要確認）」 —
  `製造ﾛｯﾄNo`: `PSJCO303` `GSJC303A` `[686,43]`, `PSJCO504` `GSJC504B` `[452,43]`, `PSJCO403` `[1921,43]`; `出荷ﾛｯﾄNo`/`製伝No`:
  `PSJCO205` `[436]`/`[438]`). **`加工手順ｺｰﾄﾞ`** is marked しない with such a 備考, yet 10 of its 12 TextBoxes carry the
  note (`PSJAO203` `GSJA203A` `[430,43]`, `PSJAO401` ×6, `PSJCO501` `GSJC501C` `[280,43]`, `PSJCO315` `[307]`; without:
  `PXJCO101` `GXJC101A` `[642]`/`GXJC101C` `[790]`): report it as one 要確認 line per book, 「項目定義（大文字変換しない）と
  設計書のどちらに合わせるか確認（ほとんどの設計書は記載あり）」, listing the cells.
- **Items 項目定義.md does not list.** A name ending in a listed code that 項目定義.md does not carry (`出庫先作業場ｺｰﾄﾞ`,
  `加工期限3ﾁｪｯｸ開始工程ｺｰﾄﾞ`) is a target by チェック観点 (an item that holds a 作業者ｺｰﾄﾞ/工程ｺｰﾄﾞ is in scope), but a prefix can
  make it a different entity (`生管理No`, `ｲﾝｸ管理No`, `部材管理No` are not 管理No) — so without the note it is **要確認**. The
  same for a worker-like name (`判定者ｺｰﾄﾞ`, `担当者ｺｰﾄﾞ`) when it holds a 作業者ｺｰﾄﾞ (its zoom is the 作業者 zoom, or a check
  reads 作業者ﾏｽﾀ with it — 課題1598): `PSJCOA06` `GSJCA06B` `[343]`, `PSJCOA09` `GSJCA09F` `[135]`. Every other unlisted
  input item, with or without the note, is not a finding: list it in the summary under 「項目定義.md への追加候補」 (項目名,
  入力可文字種, 桁数, note present, 機能ID), as my-review does.
- **Also compare within the workbook:** an input item that carries the note on one screen and not on another is a gap
  even when its name is outside the list or drifts — match by 画面項目ID when both have one, else by name with a trailing
  `ｺｰﾄﾞ` removed: `PSJCO805` `出庫先作業場ｺｰﾄﾞ` has the note on `GSJC805A`/`E`/`F`, while the same input named `出庫先作業場`
  on `GSJC805B` `[123]` and `GSJC805C` `[385]` has none. Report these as 要確認.
- **One line per item** even when two of the bullets above apply (`PSJAO401` `GSJA401B` SJA0329/SJA0334: compound and
  within-workbook — without the note at `[1135]`/`[1141]` and `[1285]`/`[1291]`, with it at `[1189]`/`[1195]` and
  `GSJA401C` `[361]`/`[367]`). When Ⅴ's TAB and 桁数 are `-` and Ⅵ makes the item unusable (those four rows, Ⅵ `[1549]`/
  `[1874]` ×), say so in the line — the designer may answer that no note is needed.

**W1b — ﾎﾞﾀﾝの画面項目ID (No.44, No.35; rule fixed 2026-10-19).** The self-check says "共通のﾎﾞﾀﾝは9xxx番台" and
a call-out says "ﾎﾞﾀﾝは全て共通のXJZ9xxx(SJZ9xxx)を利用/採番"; the designers' answer No.35 allows a WG-prefixed
`9xxx`, and the user's decision of 2026-10-19 (my-review-skills 〔ユーザー指摘 20261006 PXJCO124 BB992〕〔回答 20261006〕)
narrows it: **whatever the program's subsystem (`XJC`/`SJC`, `XJA`/`SJA`), a button first takes the `共通`
(`XJZ`/`SJZ`) `9xxx` ID of the same name; only when `共通` has no button of that name does it take its own WG's
`9xxx`** ("新規採番はSJC/SJAで採番する" — `SJA9018` 基本情報ﾎﾞﾀﾝ stays correct). So the band test (`9xxx`, not the
prefix) is the first filter, and a `共通` lookup decides the rest.
**The 共通 button list.** Use the `82.画面項目辞書_共通` index (`_shared/reference-index.md`; the orchestrator hands
its path over — standalone, build it or read the file live with `scripts/xlsx_zip.py`). Keep the `XJZ9xxx`/
`SJZ9xxx` rows whose name is non-empty: 221 IDs / 215 names on 2026-10-19 (`XJZ` 147 live — `XJZ9124`-`9135` are
struck, retired; `SJZ` 74 — `SJZ9054`/`9055` and `9077`-`9147` are blank reserved rows). Six names occur twice:
行削除 `XJZ9031`/`XJZ9142`, 一括承認 `XJZ9102`/`XJZ9159`, 検査表出力設定 `XJZ9055`/`XJZ9115`, 処理状況
`XJZ9017`/`SJZ9052`, 反映 `XJZ9065`/`SJZ9075`, ｱｯﾌﾟﾛｰﾄﾞ `SJZ9032`/`XJZ9092`. Find duplicates yourself — the
dictionary's own `重複` column (col 2, a `COUNTIF` over the name column) also marks clashes with non-button items
(完了 `XJZ9139` × because of item `XJZ0033`) and never compares the `XJZ` sheet with the `SJZ` sheet.
**Match on `表示`, not 画面項目名** — the dictionary holds the caption (as in internal-consistency check 3), and the
corpus follows it: 帳票ﾃﾝﾌﾟﾚｰﾄ削除ﾎﾞﾀﾝ / 表示 `削除` is `XJZ9008` (20 rows, `PSJAO204` `GSJA204B`, `PSJAO705`
`GSJA705B`), ﾌｧｲﾙ選択ﾎﾞﾀﾝ / `ﾌｧｲﾙの選択` is `XJZ9064`, 上移動ﾎﾞﾀﾝ / `▲` is `SJZ9062`. Fall back to 画面項目名 only
when `表示` is `-`, blank or only `※n`; a glyph caption that is not in 共通 is not a fallback case (`PSJCO204`
`GSJC204A` `[807]` 解除ﾎﾞﾀﾝ / `⊟` is not `SJZ9015` 解除). Normalise both sides: NFKC, drop all whitespace
(`SJC9044` `実　行`), a trailing key hint `(ENT)`/`(R)`/`(F9)`…, `※n`, series markers `(1-N)`/`1～15`, and a
trailing `ﾎﾞﾀﾝ` (the dictionary has `自動検索ONﾎﾞﾀﾝ`). **Exact match only** — 160 of the 311 own-band buttons with
no 共通 match *contain* a 共通 name and are different buttons (`再印刷`, `一括更新`, `ｸﾞﾚｰ行削除`, `流動停止解除`,
`ﾌｧｲﾙ選択` vs `ﾌｧｲﾙの選択` on the 名 side). **Never match a `表示` of `-`** to `SJZ9065` `-`: it means "no caption"
(18 false hits — right-click 切り取り/貼り付け on `GSJA401B`/`E`/`F`, 連番1-4 on `GSJC309A`) unless the cell says
so (`PSJAO702` `GSJA702A` `[215]` `-⏎※ﾏｲﾅｽﾎﾞﾀﾝ`). A nested 画面項目名 sits one or two columns right of the header
(`GXJC161B` `[2446]` col 6, `GSJC308A` `[1488]` col 7): take the first non-empty cell between the 画面項目名 and
表示 columns.
**Judge each non-zoom Button, in any area** (measured 2026-10-19 on 1,472 such rows in 122 books / 215 sheets):
- 共通 has the name and the ID is one of its IDs → pass (909 of the 921 rows citing `XJZ`/`SJZ`; a doc citing
  the higher of a duplicated pair passes — 処理状況 `SJZ9052` ×2, ｱｯﾌﾟﾛｰﾄﾞ `XJZ9092` ×2).
- **共通 has the name and the ID is an own-WG `9xxx` → finding, 低, 確定** (not 要確認): 「共通に同名のﾎﾞﾀﾝ
  `<ID>` があるため共通の画面項目IDを使用」. The fix is the 共通 ID; for a duplicated name, the lower number
  (numeric part, `XJZ` before `SJZ` on a tie) — still 確定. 15 rows on 11 sheets: 行削除 `XJC9083` →
  `XJZ9031` (`PSJCO309` `GSJC309A` `[1324,54]`, `PSJCO308` `GSJC308A` `[1460,54]`), 行追加 `XJC9082` →
  `XJZ9030` (same sheets `[1323,54]`, `[1459,54]`), ﾜｰｸﾌﾛｰ `SJC9004` → `SJZ9067` (`GSJA203A` `[415]`,
  `GSJA241A` `[557]`, `GSJA401A` `[312]`, `GSJC402A` `[116]`, `GSJC402B` `[140]`), 実行 `SJC9044` → `XJZ9016`
  (`GSJC509A` `[333]`), 電子配信 `XJC9027` → `XJZ9093` (`GXJC161B` `[2027]`), 設定 `XJC9009` → `XJZ9071`
  (`GXJC906A` `[474]`), 完了 `XJC9042` → `XJZ9139` in 実績表項目領域 (`GXJC130C` `[303]`, `GXJC161B` `[2446]`,
  `GSJC308A` `[1488]` — four other sheets' 実績表項目領域 already use `XJZ9139`).
- 共通 has the name and the ID is a *different* `XJZ`/`SJZ` ID → 確定 too, naming the matching ID: `GSJC402A`
  `[112]` / `GSJC402B` `[136]` 画面ｸﾘｱ `XJZ9030` (行追加) → `XJZ9003`; `GSJC604B` `[797]` 検索 `XJZ9007` →
  `XJZ9002`; `GSJC606A` `[294]` 更新 `XJZ9013` → `XJZ9007`; `GSJA205D` `[86]` 処理状況 `XJZ9009` → `XJZ9017`.
- 共通 has no button of that name → the WG's own `9xxx` is correct (No.35; 311 rows — `SJA9018` 基本情報,
  `SJC9012` 再印刷, `SJA9023` 変更履歴). Only these buttons go through the most-used-ID comparison below.
- ID blank, `-`, placeholder, malformed or outside `9xxx` → the bullets below; whenever 共通 has the name, the
  fix is that 共通 ID (50 blank/placeholder and 24 non-`9xxx` rows have one).
Glyph captions are real 共通 names (`+` `SJZ9064`, `-` `SJZ9065`, `▲`/`▼` `SJZ9062`/`9063`, `×` `SJZ9070`, `<`/`>`
`XJZ9156`/`9157`) and are matched when the caption is that glyph; `Z` `SJZ9066` is the zoom button and stays out
of W1b with the other zoom/calendar buttons, as below. Several buttons with the same caption on one sheet
(`GSJC801B` ｶﾗｰ選択 ×8 → `SJZ9056`) share the ID legitimately — not a duplicate-ID finding.
Flag, for a non-zoom Button in a `共通` area:
- ID blank or `-` (59 blank — e.g. `PSJCO805` `GSJC805A` has no ID on any of its 12 共通 buttons);
- the placeholder `XXXXXXX` (`PSJCO402`, `PSJCO403`);
- a malformed prefix (`PSJAO704` `GSJA704I` 行削除ﾎﾞﾀﾝ `XZJ9031` — `XZJ` for `XJZ`);
- an ID outside `9xxx` (14 — `XJC0323` 削除ﾎﾞﾀﾝ, `SJA0349` 削除ﾎﾞﾀﾝ, `XJZ0079` 返却ﾎﾞﾀﾝ). Name the 共通 `9xxx` of
  the same name as the fix (削除 `XJZ9008`); without one, the `9xxx` the other sheets use for that button. A
  cell holding two IDs (`SJA0873⏎SJA9048`) passes if one of them is `9xxx`.
When `表示` is `-` and the match came from 画面項目名 (`PSJCO308` `GSJC308A` 行追加 `[1459,54]` / 行削除 `[1460,54]`),
the 共通 fix stays 確定, but tell the designer to confirm in Ⅰ/the 画面ｲﾒｰｼﾞ sheet that it is not an icon button
(`+` `SJZ9064` / `-` `SJZ9065`), which would be the ID instead.
Two checks the band test cannot catch, both worth a line:
- **the same ID on two different buttons of one sheet** (not a button repeated on every detail row —
  a per-row `削除ﾎﾞﾀﾝ` sharing one ID is one control) — `PSJAO205` `GSJA205D` gives 処理状況ﾎﾞﾀﾝ
  `[86,54]` the ID `XJZ9009`, which is its own 戻るﾎﾞﾀﾝ's `[85,54]`; a duplicate ID means one label
  is wrong at runtime;
- **a button with no 共通 name whose ID differs from the one the rest of the corpus uses** for that
  button name. Build the name → most-used-ID table from the other screens you have and report a
  deviation as 要確認, naming the usual ID. (A button whose name *is* in 共通 is judged against the
  dictionary above, 確定 — not here.)
**When a sheet's whole 画面項目ID column is empty** (`PSJCO805`: all six screens, every row), do
not list every button, No and input separately — report "画面項目ID 未採番" once per sheet, with the
standard IDs you can already suggest (検索 `XJZ9002`, 画面ｸﾘｱ `XJZ9003`, ﾀﾞｳﾝﾛｰﾄﾞ `XJZ9004`, 新規登録
`XJZ9028`, 削除 `XJZ9008`, 戻る `XJZ9009`, 実行 `XJZ9016`, No `XJZ0425`) and which buttons need a new number.
Outside `共通`, zoom buttons (`表示` = `Z`, or a `…ｽﾞｰﾑ` name — 460 rows, all `-`), calendar buttons
(`ｶﾚﾝﾀﾞｰ(…)`) and tab controls legitimately carry `-`: report only a placeholder or a non-`9xxx` ID
there, never a `-` or a blank (blank is as common as `-` on zoom/calendar buttons).
Outside `共通`, a non-`9xxx` ID on a program-specific button is 要確認, not a defect — name the `9xxx`
IDs the sheet's other buttons use. Area-toggle buttons (the button that carries its area's name and
opens/closes it) are mixed in practice: `PXJCO161` `GXJC161B` 実績表項目 `XJC0252` / 不良項目 `XJC0333` /
QA判定 `XJC0334` against 分割 `XJC9087` / 保留分割 `SJC9053` / 資源/依頼ｺｰﾄﾞ `SJC9052` on the same sheet —
report them once per sheet as 要確認. A button whose ID is also a non-button item's ID on the same
sheet is a **duplicate-ID finding** (中), not a band question: `GXJC161B` 不良項目ﾎﾞﾀﾝ `[2493,54]` and the
Label 不良項目(1-N) `[2494,54]` are both `XJC0333` — the button needs its own number.
"Most-used ID" comparisons (buttons with no 共通 name only): use a prebuilt button-ID table if your prompt
names one; otherwise compare within the workbook. For a button whose name is in 共通 the dictionary is the
authority; if no 共通 index was handed over and you cannot read the file, fall back to the standard IDs
listed here (検索 `XJZ9002`, 画面ｸﾘｱ `XJZ9003`, ﾀﾞｳﾝﾛｰﾄﾞ `XJZ9004`, 更新 `XJZ9007`, 削除 `XJZ9008`, 戻る
`XJZ9009`, 実行 `XJZ9016`, 新規登録 `XJZ9028`, 処理状況 `XJZ9017`, 行追加 `XJZ9030`, 行削除 `XJZ9031` — all
confirmed in `82.画面項目辞書_共通` `XJZ(共通_JAGUR)` on 2026-10-19), say the 共通 lookup was skipped, and leave
other buttons' correct number to the designer.

**W1c — 選択 (No.48).** ("明細-type area" below = any area of repeating rows — titles with
`明細`/`一覧`/`履歴`/`通知先`…, or any area that has a `No` or `選択` item; `選択(1-N)`/`No(1-N)` are the same items —
W11 asks for that marker.) A `選択` item in a 明細-type area should be `表示` = `□` (`CheckBox`) with
画面項目ID `-`. Measured: 72 comply. Flag `表示` `-`/blank on a CheckBox 選択 (6 — e.g.
`PSJCO302` `GSJC302A` `[567]`; `PSJCO502` `GSJC502B` has two with every column blank), and a
画面項目ID on 選択 (10 — 6 of them `XJC8032`, so the designer may say it is a deliberate convention;
report it low and let them decide). A `RadioButton` 選択 (single
selection, `表示` `○` or `-`) is a different control: don't apply the `□` rule to it.
A Ⅴ `選択(ﾍｯﾀﾞｰ)` row (the select-all checkbox in the list header) follows the same rule as `選択`. The
name difference between a Ⅳ `選択(ﾍｯﾀﾞｰ)` event and the area's Ⅴ `選択` row (when that Ⅴ area has no
`選択(ﾍｯﾀﾞｰ)` row) is the intended way to tell the header event from the row event — never report the
name difference or the Ⅳ name as absent from Ⅴ (`design-doc-internal-consistency` check 6).

**W1d — No (No.49).** A `No` / `No.` item (`No(1-N)` too) in a 明細 area should be `Label`, 表示形式 `ZZ9`, 初期値
`1から連番`, 画面項目ID `XJZ0425`. Measured over 159 No rows: 51 fully comply, and the literal rule
over-fires on all three fields:
- **表示形式**: `-` in 74 rows, nearly as common as `ZZ9`. Still a finding (the rule is explicit and
  the value is needed for the display), but group it: one low-severity line per sheet, not per row.
  `ZZZ9` (a list allowed past 999 rows) is not a finding when the area note says so.
- **初期値**: `1からの連番`, and a value sourced from data (`(5).表示順`, `新規:1から連番⏎変更:(6)…`)
  are correct. Flag only `-`/blank, or `右記参照` with nothing to the right.
- **画面項目ID**: `XJA0042` is the 基準情報 dictionary's own No item and appears across 基準情報
  screens — report it as 要確認 (XJZ0425 is the common one), not as a defect. A different ID, or
  none, is a finding.

**W1e — TextBox/TextArea の桁数・入力可文字種 (call-out "属性がTextBox、TextAreaの場合は必ず
入力可能文字種、桁数を記載する").** Every `TextBox`/`TextArea` row needs a number in 桁数 and a value
in 入力可文字種. Measured: 1,555 of 1,688 comply. **Do not exempt date/time types**: `年月日(8桁)`
has 213 rows with 桁数 `8` and exactly 1 with `-`, so a `-` beside `年月日(8桁)` / `時間(4桁)` /
`数値(整数)正数` is the same omission as anywhere else. Report 桁数 `-` and 入力可文字種 `-`/blank
separately; a row missing both is one finding. `ﾊﾟｽﾜｰﾄﾞ` is a 入力可文字種 value and still needs 桁数.
A placeholder in 桁数 (`?`, `XX` — `PSJCO805` has six `?`) is the same as `-`: a length nobody has
decided yet.
**A row whose 属性 is `右記参照` is not skipped**: its attribute is given per case in 初期値/説明
(`PXJCO161` `GXJC161D` `[291]` 管理No: `属性:Label` for the first row in `[291,35]`, an input otherwise —
it has 桁数 15, TAB 2 and the upper-case note). If any case is `TextBox`/`TextArea`, apply W1e/W1f to
the row; if no case states an attribute, report 要確認. The converse — a `Label` row with TAB, 必須 or
入力可文字種 filled (`PSJCO403` `GSJC403A` `[1405]` 単価: TAB 24, 必須 ○, `数値(小数)`, 桁数 `-`, and the
check sheet has a 【単価変更時】 event) — is a finding (要確認): either the 属性 is wrong (an input) or the
input columns are leftovers; name which the rest of the doc implies.
This is stricter than, and complementary to, `xlsx-db-column-check` step 5 (which reports a `-` only
when another screen gives the same item a number): report here regardless, and don't repeat that
skill's DB-length comparison.

**W1f — 入力可文字種の画面間統一 (レビュー観点 No.42 「入力可文字種は他画面の同じ項目と同じ文字種か」).**
`xlsx-db-column-check` step 5 compares 桁数 across screens; this is the same comparison for
入力可文字種. Scope: `TextBox`/`TextArea` rows whose 文字種 is a real value (`-`/blank is W1e; a `※n`
footnote cannot be compared). Match items by **normalised 画面項目名** (strip whitespace, `(FROM)`/`(TO)`,
`(1-N)`, a trailing digit), never by 画面項目ID alone — `PSJCO403` `GSJC403A` Ⅴ's 作業工程GRP row carries 製造ﾛｯﾄNo's
`XJC0028`, which is a wrong ID (`design-doc-internal-consistency` check 3), not a 文字種 deviation.
Include `右記参照` rows as W1e resolves them. **Vocabulary**: a value outside the house forms
(`文字列(半英数)`, `文字列(半英数記号)`, `文字列(全角)`, `数値(整数)正数`, `年月日(8桁)` …) — `半角英数` with no
`文字列(…)` (`PXJCO161` `GXJC161D` `[291,30]`), `数値(少数)` — is one 低 line per workbook. `文字列(半数)` is a
house form (18 uses in 10 PHASE workbooks, no alternative spelling; designers cite the self-check sheet),
not a vocabulary outlier — compare it only in the cross-screen check below, by its evident meaning.
Two comparisons:
- **Against other programs** — report a row whose 文字種 differs from the value other programs use
  for the same item **when that value is dominant**: ≥ 5 rows from ≥ 3 distinct other programs, and
  ≥ 80 % of those rows. Use the prebuilt table your prompt names, or standalone build it and list the
  candidates (scripts under `<plugin>\skills\_shared\scripts\`):
  `python build_kind_table.py <...\01_Doc\08_機能定義書\11_工程管理> kind.tsv` (~45 s, up to 3 min on a busy machine; the script
  itself limits a folder with `PHASE*` sub-folders to the workbooks directly inside them), then
  `python kind_consistency.py kind.tsv <ProgramID>` — it prints `[row,col]` and groups the rows of one
  item with one value. **Report one finding per item and value**, listing every cell (`PSJCO805`
  ｲﾝｸ品名 on `GSJC805A`/`D`/`E`/`F` is one line). Confirm each cell in the live dump before reporting.
- **Within the program** — the same item on two of its own screens with different 文字種 (the script's
  part (b)). Report as 要確認; a date granularity difference can be intended (`PSJCO805` 回答納期 is
  `年月(6桁)` on `GSJC805C` `[412]` and `年月日(8桁)` on four other screens).
Calibrated 2026-10-02 on 1,867 TextBox/TextArea rows (live text) in the 122 工程管理 `PHASE1`-`PHASE3` workbooks:
of 231 items used on ≥ 2 sheets, 202 are consistent, and the dominant-value rule yields **13 grouped
findings (17 cells) in 8 programs**, plus 6 within-program pairs. The examples below are that 2026-10-02 snapshot,
not current state (`PSJCO204` was edited 2026-10-05 and no longer reproduces) — re-run the script — e.g. `PSJCO204` `GSJC204A` `[728,30]` 品目ｺｰﾄﾞ `文字列(半英数)` against `文字列(半英数記号)` in
54 of 54 rows (a code with a symbol could not be entered; the same sheet's ﾃｰﾌﾟﾛｯﾄNo `[744,30]` and
製造ﾛｯﾄNo `[745,30]` have the same narrowing), `PSJCO305` `GSJC305A` `[407,31]`/`[409]`
資源ｺｰﾄﾞ1/2 `文字列(全角)` against `文字列(半英数)` 18/18, `PSJAO404` `GSJA404B` `[281]` 工程ｺｰﾄﾞ
`文字列(半数)` against `文字列(半英数)` 32/32, `PSJCO204` `[854]` 識別ｶｰﾄﾞ発行枚数 `文字列(半英数)` where
every other program has `数値(整数)正数`. Items that are mixed across the corpus have no dominant value
and are **not** reported — `KC品名` (`文字列` 16 / `半英数記号` 11 / `半英数` 4), `処置指示No` 7:5,
`KC図番`, `資源GRP`. Severity: 中 when the screen's type is narrower than or incompatible with the
dominant one (`半英数` vs `半英数記号`, `全角` vs `半英数`, a string type where others use `数値`, and
`数値` where others use `文字列` — leading zeros and letters are lost); 要確認 otherwise (a broader or
merely different type — `文字列(半角)` vs `文字列(半英数記号)`, `数値(整数)` vs `数値(整数)正数`, where a
negative entry may be intended).
Note that the dominant value can contradict the call-out "ｺｰﾄﾞ/No/ｷｰは半角英数": 品目ｺｰﾄﾞ, 製造ﾛｯﾄNo and
ﾃｰﾌﾟﾛｯﾄNo are overwhelmingly `半英数記号`. Follow the corpus here and do not raise that call-out against them.

**W1g — ｽﾞｰﾑﾎﾞﾀﾝの表示・説明 (レビュー観点 No.38 「G1)検索条件領域（他Gも）のズームの表示列はZの記載があるか。
説明列に「Ⅳ．画面項目ｲﾍﾞﾝﾄ詳細 参照」の記載があるか。」).** A zoom button is a Ⅴ row, in any area, whose 属性
is `Button` (first line — `Button⏎※5` counts) or `その他` (基準情報 sheets write zooms that way:
`PXJAO802` `GXJA802A` `[196]`), and whose `表示` is `Z` **or** whose 画面項目名 contains `ｽﾞｰﾑ`/`ズーム`
— recognise it by either, because each finding below breaks one of the two (`PXJCO134` has `ｽﾞｰﾑ` names
with `表示` `-`; `PSJCOA09` `GSJCA09F` `[133]`/`[138]` `管理加工GRPｿﾞｰﾝ` is a zoom only by its `Z`).
Out of scope: `ｶﾚﾝﾀﾞｰ(…)` and other buttons; `ｽﾞｰﾑｲﾝ`/`ｽﾞｰﾑｱｳﾄ` (diagram magnification, `PSJAO704`
`GSJA704B` `[557]`/`[558]`); the `Label` rows `F9:ｽﾞｰﾑ` (共通 key guide, 13 rows) and `ｽﾞｰﾑ名`. Columns as in
the parse rule above: `表示` by its exact label (`表示形式` also starts with 表示), 説明 by prefix — it reads
`説明/⏎表示時参照ﾃｰﾌﾞﾙ` or `説明／⏎表示時参照ﾃｰﾌﾞﾙ` (full-width slash, `PXJCO129` `GXJC129B` `[614,43]`), and a
lookup on the half-width form alone found no 説明 column on 125 zoom rows. Two rules:
- **表示 = `Z`.** Anything else — `-`, blank, a caption — is a finding.
- **説明 refers to Ⅳ.** After removing whitespace (half/full-width), 説明 must match
  `Ⅳ[.．]?画面項目(ｲﾍﾞﾝﾄ|イベント)詳細.*参照`. All of these are compliant: `Ⅳ．画面項目ｲﾍﾞﾝﾄ詳細 参照`,
  `Ⅳ.画面項目ｲﾍﾞﾝﾄ詳細参照`, full-width `イベント` (the self-check sample's own `[321,43]`), a qualifier
  (`…詳細.G1)検索条件領域(No.2)参照`, `…詳細.取引先ｽﾞｰﾑ参照`), and trailing text (`…参照⏎※1`,
  `…参照行追加ﾎﾞﾀﾝで追加した行のみ、表示`). A bare `Ⅳ参照` would not match; it does not occur in the corpus, so
  if you meet one, report it as 低 wording rather than as a missing reference. `-`, blank, or a prose
  description of the zoom is a finding — the prose restates Ⅳ and drifts from it: `PXJCO163` `GXJC163B`
  `[1005]` says `画面.資源ｺｰﾄﾞをもとに資源ｽﾞｰﾑを起動` while Ⅳ `[745]` also passes 有効期限ﾌﾗｸﾞ.
Calibrated 2026-10-05 on the 122 工程管理 `PHASE1`-`PHASE3` workbooks (live text): **535 zoom buttons on 136
sheets** (4 `ｽﾞｰﾑｲﾝ`/`ｱｳﾄ` excluded); 524 have `表示` `Z` and 523 carry the Ⅳ reference (485 in the two
plain forms, 38 variants). Findings — **11 `表示` on 4 sheets, 12 `説明` on 5 sheets**:
- `表示`: `PXJCO134` `GXJC134A` — 8 of its 9 zooms `-` (`[506]` 処置指示Noｽﾞｰﾑ … `[534]` 停止工程ｽﾞｰﾑ; only
  `[508]` KC品名ｽﾞｰﾑ has `Z`);
  `PXJAO233` `GXJA233B` `[584]` 不良項目ｺｰﾄﾞｽﾞｰﾑ `-`; `PXJAO701` `GXJA701B` `[1349]` 資源GRPｽﾞｰﾑ blank;
  `PSJCO205` `GSJC205A` `[451]` ｵｰﾀﾞｰ工程属性(共通)ｽﾞｰﾑ `工順詳細` with ID `SJC9061` — a captioned
  button that opens a zoom, so 要確認 (it may be meant as a text button).
- `説明`: `PSJCO805` `GSJC805B` `[121]`/`[124]`/`[135]` and `GSJC805C` `[383]`/`[386]`/`[389]` blank;
  `PSJAO704` `GSJA704E` `[172]`/`[176]` `-`; `PSJAO501` `GSJA501B` `[477]` `-`; `PXJCO163` `GXJC163B`
  `[953]`/`[1005]`/`[1008]` prose.
Severity 低 (the event itself is specified in Ⅳ; this is how Ⅴ points at it), except 要確認 for a caption in
`表示`. **Group by sheet**: one line per sheet and rule, listing the rows (`PXJCO134` `GXJC134A` is one line
of 8). When a zoom has no Ⅳ event at all, that is a cross-reference gap (`design-doc-internal-consistency`)
— mention it, don't count it here. A misspelt name such as `ｿﾞｰﾝ` belongs to the typo check.

### W2 — 項番の飛び・重複 (No.6) (formerly design-doc-internal-consistency check 10)

Every numbered list in 表紙 and the four sheet types (機能定義書, 画面設計書, ﾁｪｯｸ処理設計書, 更新条件表) — a
column (≤ col 8) whose header cell is `No.`/`No`/`項番`, followed by integer cells — must run 1, 2, 3 … This
excludes 表紙 Ⅲ．改訂履歴, which is not reviewed (designers' answer 2026-10-02 No.48/50/73-76/102). Also the circled
section numbers of 機能定義書 Ⅳ (`A-①`, `A-②` … per letter), and **a run of circled step numbers inside
one cell** — split the cell on newlines and read the line-initial ①②③…; they must not repeat or skip
(`PXJCO125` `画面設計書(GXJC125A)` `[416,24]` ①②**②**). A `※1` or a mid-line circled reference is not a step.
Apply this in-cell rule to Ⅳ prose only (機能定義書 Ⅳ, 画面設計書 Ⅳ). Elsewhere a line-initial `①.` followed
by an item reference is a source reference, one per condition branch — `PXJCO161` `更新条件表(TXJCM008)`
`[140,18]` `①.G4).連結完了工程＝空白の場合、NULL⏎①.G4).連結完了工程≠空白の場合、…` cites 更新概要's source ①
twice and is not a ①① duplicate (~9 such false hits on that workbook).
The same applies to **parenthesised step numbers** `1)`, `2)`, `3-1)`, `3-2a)` at line start — inside one cell
or one per row down a `※n` event block of 画面設計書 Ⅳ (the block ends at the next `※n` heading). Each level
(`n)`, `n-m)`, `n-ma)`) is its own series under its parent: `PSJCO403` `GSJC403A` ※2 `[1176,4]`/`[1177,4]`
both `2)` with no `1)`, ※10 `[1254,6]`/`[1255,6]` both `3-2a)` (meant `3-2a`/`3-2b`). A `2-2)を繰り返して` reference
mid-line is not a step.
**ﾁｪｯｸ処理設計書 is the exception to the
list-break rule**: its number column is col 1 under the header `No` (`[8,1]`; `[8,3]` is `ﾁｪｯｸ項目`, and when
matching header labels normalise half-width `･`/`・` — `[8,14]` reads `ﾁｪｯｸ内容･経緯`), and **each `【…】`
heading in col ≤ 3 ends the current list and starts a new one** (`[9,3]` `【検索ﾎﾞﾀﾝ押下時】`, `[40,3]`
`【実行ﾎﾞﾀﾝ押下時】` on `PXJCO125`) even though it sits right of col 1 — the general rule below would never
fire there. **Except** a heading that repeats the event already open with trailing text starting
`上記` — `PXJCO161` `ﾁｪｯｸ処理設計書(GXJC161B)` `[267,3]` `【実行ﾎﾞﾀﾝ押下時】上記ﾁｪｯｸ処理で1件もｴﾗｰにならなかった場合、実行する`
inside the 【実行ﾎﾞﾀﾝ押下時】 of `[22,3]`, numbering 236 → 237 — is a sub-heading: the list continues.
A bare heading repeated verbatim further down is still a new
list — scan it explicitly or its defects are missed (`PXJCO129`
`ﾁｪｯｸ処理設計書(GXJC129A)` `[16,1]`-`[18,1]` = 5, 6, 7 after 1-6; `GXJC129B` `[96,1]`/`[98,1]` both 84).
Elsewhere, **end a list only on a heading at or left of the number column** (an area title, `Ⅳ．…`, `【…】`;
col ≤ 3 for the usual col-2 number column) — the Ⅴ 説明 column (col 43)
routinely holds `Ⅳ．画面項目ｲﾍﾞﾝﾄ詳細 参照`, and treating that as a section break hides duplicates
(`GSJA704J` `[255,3]`). A `【…の場合】` condition line inside a table is a branch caption, not a heading —
the list continues (`PXJCO161` `GXJC161F` `[58,5]` `【(3)で取得した内外作区分="1"(社外)の場合】` between 検索条件
8 and 9). Zero-padded values are data, not numbering (`GXJC161B` `[2146,6]`/`[2147,6]` `003`/`004` under a
`層No` header in a worked example).
**Judge the sequence on live numbers only**; a struck row that still shows its
old number (`ﾁｪｯｸ処理設計書(GSJA704B)`: live 1, struck 2 and 3, live 2) is not part of the sequence and
must not produce a "backwards" finding — consult the struck numbers to classify a gap (below).
**Also include the numbered sub-tables of 画面設計書 Ⅲ．画面表示仕様** (取得項目 / 検索条件 / 結合条件 / ｿｰﾄ順 /
集約条件, no `No.` header): the number column is **the column of that table's own label**, so detect it
per table — col 4 at top level, further right in a nested block (`PXJCO125` `GXJC125A` `[73,6]` 取得項目
→ `[75,6]` 1, `[76,6]` 検索条件 → `[77,6]` 1). Each list starts after its label row and ends at the next
label or block at that column or left of it. These were not part of the corpus calibration, but they hold real defects
(`PSJAO704` `GSJA704B`: ｿｰﾄ順 `[179,4]` 2→2, 検索条件 `[224,4]` a live row with no number where the struck
`4` was, `[454,4]` 3→5).

Normalise before flagging — measured, the naive check fires ~150 times on 94,445 numbered cells and
most of it is structure:
- **A drop back to 1 is a new list**, not an error (ﾁｪｯｸ処理 restarts per `【…押下時】` event; 39 such).
- **A gap left by a struck row is a finding — the rows after it must be renumbered** (user decision
  2026-10-19, my-review チェック観点 〔課題152-1085〕: 取り消し線で行を削除したら、その後ろの項番を振り直して
  いるか). A deleted row stays in place in strikethrough; the live rows below it must still run 1, 2, 3 ….
  Measured 2026-10-19 on the 122 工程管理 `PHASE1`-`PHASE3` books: of the struck runs between two live numbers,
  667 were followed by renumbered live rows (575 No. columns, 92 Ⅲ sub-tables; also 22 of 22 `A-①` sections
  and 30 in-cell ①② runs renumbered in place) and 61 were not (29 + 32, in 40 lists, 19 sheets, 16 books) —
  renumbering is the norm, the gap is the defect. Examples: `PSJAO241` `更新条件表(TXJAM002)` `[60,2]` struck
  `46` 代表製品ｺｰﾄﾞ, live 45→47 in all four update blocks (`TXJAM002WF` 47→49 likewise; ﾃｰﾌﾞﾙﾚｲｱｳﾄ itself was
  renumbered — 社内管理番号 is its No.46); `PSJCO308` `GSJC308A` Ⅴ `[1188,3]` struck 26 (col 59 note
  `No26の行を削除`) and `[1194,3]`-`[1195,3]` struck 32/33, live 25→27, 31→34; `PXJCO161` `機能定義書(PXJCO161)`
  `[443,7]`/`[451,7]` 20→22, 28→30; `PSJCO404` `GSJC404A` G2) `[1723,3]` 1→3; `PSJCO803` `GSJC803A` 検索条件
  `[91,4]`-`[93,4]` 13→17; `PSJAO204` `GSJA204B` 取得項目 `[106,4]`-`[124,4]` every even number struck.
  **How to decide**: read the list with its struck numbers in sheet order — `live_dump.py`'s digest keeps
  them; the COM digest drops a bare struck number as filler, so there look for **deleted content on the rows
  between** the two live numbers. Report when live `a` is followed by live `b > a+1` and the missing numbers
  belong to struck rows between them — or when a list's first live number is `k+1` with struck `1`..`k` above it
  (`PSJCO308` `ﾁｪｯｸ処理設計書(GSJC308A)` 【実行ﾎﾞﾀﾝ押下時】 `[107,1]`/`[108,1]` struck 1/2, live 3-47 →
  「No.3以降を2つ繰り上げ」). Numbers quoted inside revision memos (col 59, col ≥ 100) are not citations. Not a finding:
  - struck `k` followed by live `k` (renumbered, or the row replaced in place), or a struck row still showing
    its pre-renumbering number (`PSJAO203` `GSJA203B` `[1285,3]` struck 21 between live 19 and 20; 271 such) —
    the live sequence is continuous, never call it backwards;
  - a struck run at the end of a list (273), a struck header (the whole table is deleted), a superseded sheet;
  - in-place renumbering in a heading — old number struck, new one typed beside it (`PXJAO243` `[128,3]`
    `B-②③` live `B-③`; `PXJCO152` `[84,3]` live `A- ③`): take the number from the live text, allow
    whitespace after `A-`, and fold ➀-➉ (`PSJAO401` `[312,3]` `F-➅`) into ①-⑩;
  - in-cell ①② where the strike also removed a line break, so the next step now sits mid-line
    (`PSJAO241` `GSJA241B-規格情報` `[1105,20]` `…戻る。⑤…`, `PSJCO501` `GSJC501B` `[790,24]`) — read a circled
    step after `。` too; the corpus has no real in-cell strike gap;
  - a struck row whose only live text is a `-` placeholder anywhere, or text in col ≥ 54 only (画面項目ID / SQL)
    or in the revision memos (col 59, col ≥ 100) — the row is still deleted (`PSJCO308` `[1188,54]` `-`).
  Reported differently: the number struck but the row content live (`GSJA704B` 検索条件 `[224,4]` struck `4`
  over a live `B.承認状態 NOT IN …`) — the deletion is unfinished, 要確認; the content struck but the number
  live (`GSJA704B` 【引戻ﾎﾞﾀﾝ押下時】 `[26,1]`-`[28,1]` live 2/3/4 over struck checks) is an empty live item —
  要確認; a struck row whose content reappears live elsewhere in the list (`PXJCO130` `GXJC130B` `[905,5]`-
  `[909,5]`: 1, 2 製伝No, 2 出荷ﾛｯﾄNo, struck 3 製伝No, 4) is one 「行移動後の振り直し漏れ」, not a duplicate plus a gap.
  Severity 低, one line per list naming the first live number to change (`No.47以降を1つ繰り上げ`); the same gap
  in repeated blocks of one sheet (TXJAM002 ×4) is one line. 中 when the numbers are cited elsewhere
  (`No.5`, `(n).`, `A-⑥ 参照`) — say that the citations must be renumbered with the list. The Ⅲ block headings
  `(n)` are not part of W2 (their gaps — 29 left, 29 renumbered in the corpus — are cited by number all over the
  doc; check 12 resolves those citations).
- **Numbers that were never written up** — pre-numbered rows with every other column empty
  (`PSJCO403` `ﾁｪｯｸ処理設計書(GSJC403A)` `[12,1]`-`[39,1]`: all 13 events from 【検索ﾎﾞﾀﾝ押下時】 to
  【単価変更時】) — are not a numbering defect. They are a finding of their own: one line per sheet, 中,
  "ﾁｪｯｸ内容未記載" listing the events; an event with no check says so (`[10,14]` `ﾁｪｯｸ無し` under 【初期処理】).
- **A constant step of 2 over three or more items** (`PXJCO906` `GXJC906A` 1, 3, 5, 7 in col 6) is a
  two-row item layout, not missing numbers.
- A sub-number (`A-②-1`, `A-②(1)`) belongs to its own series; don't fold it into the circled list.
What survives is real: **duplicate** (16 — `PSJAO704` `GSJA704J` `[255,3]` 9→9, `PSJCOA09`
`GSJCA09C` four `3`s in a row), **gap** (33 — `PSJAO704` `GSJA704F` `[174,3]` 4→6), **typo / backwards**
(16 — `PXJAO701` `GXJA701A` `[625,3]` 11→**123**→13, i.e. `12` mistyped; `GSJA704F` is in Ⅳ．画面項目ｲﾍﾞﾝﾄ詳細,
not Ⅴ — say which section), **list not starting at 1** (4),
and in 機能処理概要 (11 lists) — a skipped circled number (read from the live text — `PXJCO152` `A`, once cited here as ①②⑥⑦⑧, is ①-⑧ live after in-place renumbering), a duplicate
(`PSJCO402` `A`/`B`: ④④), and a section filed under the wrong letter (`PSJAO704`: inside the `E` block,
`[143,3]` reads `F-⑥.戻る処理`, so E jumps ⑤→⑦ — the `E-⑥` was written as `F-⑥`; F itself is fine). Severity 低, except a duplicate/misfiled
circled section that another doc cites by number (`A-⑥ 参照`), which is 中 — the citation now points at
the wrong section. Some lists interleave two sequences in one column (`PXJAO243`
`更新条件表(TXJAM023)` col 2: 22, 25, 23, 29, 24, 35 …); report it once as "番号が二系統混在" rather than
as a cascade of gaps and backward steps.

### W3-W5 — 記述ルール from the self-check workbook (formerly naming-standard-compliance step 7)

(`01_Doc\08_機能定義書\11_工程管理\XXXXX000_ｾﾙﾌﾁｪｯｸ用.xlsx`,
call-outs on its sample sheets). Calibrated on 2026-10-01 over 120
工程管理 `PHASE1`-`PHASE3` workbooks; counts and examples are one snapshot — re-derive every verdict.

**W3 — 画面表示仕様の各ﾌﾞﾛｯｸ末行に取得件数.** Call-out on 画面設計書 Ⅲ: "取得件数を各末行に記載する".
Every block of 画面設計書 Ⅲ．画面表示仕様 that starts with `参照ｴﾝﾃｨﾃｨ` **and has a `取得項目`
table** must close with a `取得件数` row (`[27,4]=取得件数 [27,9]=1件 [27,15]=取得できない場合 [27,24]=-`).
Don't fix the column: a nested child block starts further right and so does its 取得件数
(`PSJCO503` `GSJC503A` `[156,6]` … `[172,6]`). A block ends only at a label or block title at its
column or left of it — **not at an opening bracket**, which sits one column left of the No. (W6
anatomy): `PXJCO161` `GXJC161A` `[369,5]` `(` belongs to 検索条件 7 of the col-6 block whose 取得件数 is
`[373,6]`. Scope is 画面設計書 only — a ﾁｪｯｸ処理設計書 Ⅱ block with
参照ｴﾝﾃｨﾃｨ is not covered by this call-out.
- Exempt a block with no 取得項目 — a sort-only sub-block under a 集計単位 variant (`PXJCO164`
  `GXJC164A` `①集計単位="管理No"` … 参照ｴﾝﾃｨﾃｨ/集計条件/ｿｰﾄ順 only) or a `UNION ALL` of two earlier
  blocks (`PSJCO505` `GSJC505A` `[1044]`). 14 such blocks in the corpus.
- Measured: 1,007 of 1,058 blocks comply. **Missing — 低** (7: `PSJAO704` `GSJA704A` `[213]`,
  `PSJCO503` `GSJC503A` `[432]`, `PXJCO128` `GXJC128B` `[124]` …).
- **Legacy shape** — the count written as `想定件数 0件以上` on the 取得項目 header row instead of a
  closing 取得件数 row: 44 blocks in 5 sheets (`PSJCO602` `GSJC602A` alone has 16). Report once per
  sheet as 低 ("旧書式。末行に取得件数を記載"). A block with **neither** shape on a legacy sheet
  (`GSJC602A` `[264,4]`, `[462,4]`) is the plain "missing" finding, listed separately.
- A 取得件数 row present but with **no 件数** (`取得できない場合 -` only; 43 rows, against 551 `1件` and
  409 `複数件`) — 低: the reader can't tell whether the fetch is single- or multi-row (レビュー観点 No.25).
- **An unfilled template Ⅲ** — aliases with no entity names, numbered 取得項目/検索条件 rows with nothing in
  them, the template `取得件数 … 取得できない場合 -` (`PSJCO403` `GSJC403B` `[76,4]`-`[107,4]`, `GSJC403C`/`D` `[36,4]`-`[67,4]`) — is not
  a 件数 finding: report "Ⅲ 未記載" once per sheet instead of a line per block. A single stray template
  block inside an otherwise filled Ⅲ (`PSJCO403` `GSJC403A` `[1103]`-`[1136]`: title `()**取得`, empty
  取得項目 and 結合条件 rows, `取得件数` with no 件数) is likewise one 「未記載ﾌﾞﾛｯｸ」 line, not a 件数 finding.

**W4 — ﾚｽﾎﾟﾝｽ定義の表記.** Call-out on 機能定義書: "「ｼｽﾃﾑ共通設計書.ﾚｽﾎﾟﾝｽ 参照」に統一". Read the body
of 機能定義書 `Ⅶ．ﾚｽﾎﾟﾝｽ定義`. Measured over 109 sheets: 97 read exactly `※ｼｽﾃﾑ共通設計書.ﾚｽﾎﾟﾝｽ 参照`.
- `※呼び出し元で記載` / `※呼出元で記載` (9) — every one is a **サブプロ/バッチ** (`S…B…`), whose response is
  the caller's; correct, don't flag.
- `※06-09_ﾚｽﾎﾟﾝｽ一覧_工程管理を参照` (`PSJCO602`, `PSJCO604`) — 要確認: either the program has its own
  responses (then `design-doc-internal-consistency` check 2 verifies 06-09) or it should use the
  standard wording.
- Any other wording of the standard reference (missing `※`, `ｼｽﾃﾑ共設計書`, extra text) — 低, give the
  exact standard string.

**W5 — 画面名の後ろに画面ID.** Call-out on 機能定義書: "画面名を記載する場合は後ろに画面IDを記載すること".
In 機能定義書 `Ⅳ．機能処理概要` and 画面設計書 `Ⅳ．画面項目ｲﾍﾞﾝﾄ詳細`, a known screen name followed by
`画面` (`取引先詳細画面`) in a sentence that transitions to, opens, returns to or shows it
(`遷移`/`起動`/`戻る`/`表示する`/`開く`/`呼出`) must be followed by `(<画面ID>)`
(`取引先詳細画面(GXJA802B)に遷移する`). The screen-name list covers every visible 画面設計書 under
`01_Doc\08_機能定義書` (all WGs), not just this workbook — the name you meet is often another program's
screen. Its header row is found by label: the row (3-5) whose col 5 reads `画面ID` gives the ID in
col 10 and the name in col 15 (row 4 is `ﾌﾟﾛｸﾞﾗﾑID` in 04_品質管理/05_受注出荷, so never read a fixed
`[4,10]`). Use the prebuilt list your prompt names; standalone, build it with
`python _shared/scripts/build_screen_list.py <...\01_Doc\08_機能定義書> <out.tsv>` (~9 min cold). Its
columns are `name`, `screen_id` (header), `sheet`, `workbook`, `sheet_id` (the ID in `画面設計書(<ID>)`).
**Key a screen by `sheet_id` when present**, not the header ID: copied sheets keep a stale header
(`PSJCO403` `GSJC403B`/`C`/`D` all carry `GSJC403A` in `[4,10]`), so keying by header hides the program's own
screens and W5 ends up proposing another program's ID (`GSJC404B`). A header ID ≠ sheet-name ID is
`naming-standard-compliance`'s finding, not W5's — but the header **name** beside a stale ID is stale
too (`GSJC403B`/`C`/`D` all read `社内加工ﾃﾞｰﾀ作成`), so for those sheets take the screen name from the
機能定義書 Ⅳ block heading of that letter (`PSJCO403` `[158,3]` `B.予定金額設定`, `[192,3]` `C.実績ﾌｧｲﾙ取込`,
`[206,3]` `D.予定金額設定取込`). Normalise the header name first: some end in `画面` (`受入入力画面`),
most don't, so match `name` + optional `画面`. The program's **own** screens count too
(`PSJCO602` `[52,4]` `棚卸用仕掛在庫ﾃﾞｰﾀ作成画面を表示する` → `(GSJC602A)`).
**The screen must be the object of the verb** — `…画面に遷移する` / `…画面に戻る` / `…画面を起動する` /
`…画面を表示する` / `…画面を開く` / `…画面に起動する` / `…画面へ遷移する`. Normalise full-/half-width
parentheses before matching (`承認ｸﾞﾙｰﾌﾟ（ﾕｰｻﾞｰ)登録画面` = `承認ｸﾞﾙｰﾌﾟ(ﾕｰｻﾞｰ)登録画面`). An abbreviated name
(`承認ﾌﾛｰ一覧画面` for `ﾜｰｸﾌﾛｰ承認ﾌﾛｰ一覧`) or a dropped `画面` (`…登録に遷移`) is 要確認 with the
candidate ID, not a W5 finding. `…画面に表示する` / `…画面で選択された…` put data *on* a screen and
are not this rule (`PSJCO602` `[145,4]` `…集計し、棚卸用仕掛在庫ﾃﾞｰﾀ作成画面に表示する。`). Don't scan
other sections: overview prose (Ⅰ．機能概要) and generic words (`画面ｸﾘｱ`, `呼出元画面`) are not this rule.
The 機能定義書 Ⅳ screen-block headings `A.<画面名>` / `B.<画面名>` (`PXJCO125` `[86,3]` `A.ﾛｯﾄ取消画面`)
are titles, not sentences — exempt them.
`ﾀﾞｳﾝﾛｰﾄﾞ画面` is excluded although `GSJA702A`'s header name is `ﾀﾞｳﾝﾛｰﾄﾞ`: the common download screen
is cited by program ID in the house wording (`【共通】ﾀﾞｳﾝﾛｰﾄﾞ(PSJAO702)を起動する`), and the bare
`ﾀﾞｳﾝﾛｰﾄﾞ画面の戻り値…` phrases are fixed template sentences. When a name matches both the program's own screen and another program's, prefer the own one.
`名称(ID)画面` (`取引先詳細(GXJA802B)画面に遷移`) carries the ID and passes; mention the house order
`名称画面(ID)` once at 低 at most. So does the prefix form `<画面ID>_名称画面` (`PXJCO161` `GXJC161B`
`[1825,24]` `GXJC161D_実績入力(積層入力)画面を起動する`, `GXJC161A` `[752,24]`
`PXJCO130_ﾛｯﾄﾄﾚｰｽ.GXJC130B_ﾛｯﾄﾄﾚｰｽ(作業実績)画面へ遷移する`). A **program** ID in the parentheses
(`機能定義書` `[213,4]` `流動停止解除画面(PXJCO134_流動停止解除)に遷移する`) is 要確認: give the candidate
screen IDs of that program from the screen list. Several names map to more than one ID
(`社内加工単価登録` GSJC401A/GSJC402A, `工順比較` GSJA401G/GXJC124B, `工程詳細` GSJA401C/GXJA243B) — give
the candidates, don't guess.
Measured in that scope: 405 mentions carry the ID, **310 don't, across 110 sheets** — a widespread
omission, so report it **once per sheet, 低**, listing the cells and the ID to append
(`PSJAO704` `機能定義書` `[70,4]` `承認ｸﾞﾙｰﾌﾟ一覧画面に遷移する` → `承認ｸﾞﾙｰﾌﾟ一覧画面(GSJA704G)`). When the
name matches more than one screen ID, give the candidates rather than guessing.

### W6 — 画面表示仕様の検索条件と結合 (No.21/22, call-out)

Sources: `レビュー観点` No.21 「表の検索条件の演算子（=、LIKE）があっているか」, No.22 「表の検索条件のコード系は
前方一致、品名の名称系は部分一致となっているか」, and the call-out on `画面設計書(GXJA802A)` `@r142c54`:
「結合条件に"INNER JOIN"と"LEFT JOIN"が混在する場合は"INNER JOIN"を上部に固めて記述し、以降に"LEFT JOIN"を記述すること」.
Scope: 画面設計書 `Ⅲ．画面表示仕様` only, live text only (a struck row is not a condition). Calibrated
2026-10-05 on the 93 工程管理 `PHASE1`-`PHASE3` workbooks that have a 画面設計書 (216 sheets, 1,223
検索条件 tables / 6,782 rows, 414 blocks with 結合条件) — re-derive every verdict from the dump.

**Anatomy.** A block opens with `参照ｴﾝﾃｨﾃｨ` (label col = the block's column, 4 at top level, 5/6 when
nested); the rows under it map an alias (col +8) to an entity (col +10) — `Y`=`画面`, `Z`=`ﾛｸﾞｲﾝ情報`,
others are tables or earlier queries (`(4)-②受入済取得`). A `検索条件` table has no header row: each
row is No. (label col), left side (label col +2, e.g. `A.取引先ｺｰﾄﾞ`), **operator**, right side, then
notes (`※1`, `OR`, `)`) further right. **An opening bracket sits one column left of the No.**
(`PSJCO309` `GSJC309B` `[132,3]` `((`, `PSJCO405` `GSJC405A` `[96,3]` `(`) — it does not end the table; read the row. Ignore the revision margin
right of the form (col ≥ 100, typically 105-116: `2024/2/9 平島 改訂履歴No.2 変更`, `2026/9/15 宮園
順番を変更`) — it is change history, not a note. **Find the operator column per table** as the column that holds
the comparison tokens (`=`, `LIKE`, `<>`, `>=`, `<=`, `IN`, `IS`, `IS NOT`); it is label col +20 in the
standard layout (`[83,4]` → `[83,24]`, right side `[83,28]`), but a nested block can shift it
(`PSJCO403` `GSJC403A` `[229,22]`), so never read a fixed column. A token may carry a leading space
(`' LIKE'`). House vocabulary, measured: `=` 5,476, `LIKE` 512 (always upper case in the tables),
`<>` 153, `<=`/`>=` 292 (ranges `Y.xxx(FROM)`/`(TO)`), `IN` 89, `NOT IN` 8, `IS [NOT] NULL` 23. **The
match mode is written as text after the screen item, not as wildcards**: `Y.取引先ｺｰﾄﾞ(前方一致)` (412
LIKE rows), `Y.取引先名(部分一致)` (70), occasionally `(完全一致)`; no 検索条件 cell writes `%` or
`'%'||…||'%'` (those appear only in the developer SQL to the right, e.g. `PSJCO403` col 55, which the writing
rules do not cover — `xlsx-db-column-check` S14 compares it with its block). An operator cell holding `※n` (`PXJCO128` `GXJC128B` `[315,24]` `※8`: the operator
depends on 停止区分) is defined by that footnote — judge the footnote, not the cell.
A `※n` on the row points to a footnote `※n.…` (or `※n …`) at or left of the block's label column, possibly one
shared by several blocks (`PSJCO403` `GSJC403A` `[534,5]` `※1 G1)の検索条件が指定された場合のみの条件` serves
col-6 blocks above it) — **it can sit far below**
(`PXJCO131` `GXJC131A` `[237]` → `[615,4]`), so resolve it to the next `※n` footnote line after the row,
not within a fixed window. Joins are written as their own tables, one per joined alias:
`結合条件(A LEFT JOIN B)` / `(A INNER JOIN B)` / `(A LEFT OUTER JOIN B)` / `結合条件 A INNER JOIN B` /
`(A,B LEFT JOIN C)` at the block's label column, each followed by numbered `=` rows; `(+)` notation is
not used.

**W6a — 検索条件の演算子・一致方法 (No.21/22).** "Screen search input" below means a row with the `画面`
alias (`Y.…`, `Y.G1).…`) on **either** side — `Y.G1).出荷日From <= A.出荷日` (`PSJCO403` `GSJC403A`
`[364,8]`/`[471,8]`) counts; "left side" below then means the non-`Y` side — **and** whose own note or resolved `※n` footnote says the
condition applies only when the value is entered (`値が入力されていた場合のみ検索条件に含む`,
`未入力の場合、検索条件から除外`, `…に入力がある場合のみ…`, `G1)の検索条件が指定された場合のみ…`). A `Y.` row
without such a note is usually a key lookup (self-check sample `GXJA802A` `[233]` `A.取引先ｺｰﾄﾞ = Y.取引先ｺｰﾄﾞ`, a
detail screen's own key, a `③品目ﾘｽﾄ取得` sub-query) where `=` is right — don't apply a/c/d to it.
Item type comes from the left side's column name: **名称** = ends in `名`/`名称`/`略式名`/`ｶﾅ`
(`作業者名`, `取引先名`, `選択肢名`); **品名-ID** = `KC品名`/`IS品名`; **code** = ends in `ｺｰﾄﾞ`/`No`/`GRP`/`ID`
(`品目ｺｰﾄﾞ`, `管理No`, `加工GRP`, `ﾜｰｸﾌﾛｰID`); `図番`/`型番` are neither.
- **a. `LIKE` with no match mode — 中.** A `LIKE` row (any right side) with no `前方一致`/`部分一致`/
  `後方一致`/`完全一致`, no `%`, no `先頭n桁` in the right side or its notes, and no footnote that states the
  match. Without a wildcard `LIKE` behaves as `=`, so either the operator or the missing `%` is wrong.
  Measured: 19 rows in 4 programs — `PSJCO404` `GSJC404A` `[126,24]` `A.ｷｰ3 LIKE "300"` (the 取得項目 reads
  `SUBSTR(A.ｷｰ3,4,2)`, so a prefix was meant: `"300%"`), `PSJCO403` `GSJC403A` `[163,26]` `A.ｷｰ3 LIKE
  ﾒﾆｭｰﾊﾟﾗﾒｰﾀ`, `PSJCO201` `GSJC201B` `[256,24]` `A.部門GRP LIKE Z.部門GRP` (every other block uses `=` for
  部門GRP), and `PSJCO309` `GSJC309B` `[134,24]`/`[135]`/`[138]`/`[139]` (again at `[278,25]`-`[283]`, and on
  `GSJC309C`) — `((A.KC品名 >= Y.KC品名(開始) AND <= Y.KC品名(終了)) OR A.KC品名 LIKE Y.KC品名(開始) OR
  … LIKE Y.KC品名(終了))`, same for 製造ﾛｯﾄNo: the LIKE branches only add anything with a `%`. Report one
  line per table, listing the rows. Not findings:
  a footnote that defines the match (`PXJCO131` `GXJC131A` `[237,24]` `LIKE Y.作業場ｺｰﾄﾞ ※1,※11` →
  `※1. 画面.作業場条件設定=ﾁｪｯｸ無しの場合は前方一致、ﾁｪｯｸ有りの場合は完全一致`), and `Y.品目ｺｰﾄﾞ(先頭6桁)`
  (`PSJAO401` `GSJA401B` `[590,24]`, a prefix of the input — 3 rows).
- **b. `=` with a match mode — 中.** `=` whose right side or note says `部分一致`/`前方一致`/`後方一致` or
  carries `%`: the operator contradicts the text. Measured: `PSJAO501` `GSJA501A` `[170,24]`
  `A.実績表項目ID = Y.実績表項目ID(前方一致)`. This takes precedence over d and f (one finding per row).
  **Exempt** a left side that is a function cutting the column to the input's span —
  `SUBSTR(A.製造ﾛｯﾄNo,TO_NUMBER(F.FROM),…) = Y.製造ﾛｯﾄNo(部分一致)` (`PXJCO134` `GXJC134A` `[140]`/`[141]`,
  `PXJCO128` `GXJC128B` `[331]`/`[332]`, `GXJC128C` `[110]`/`[111]` — 6 rows) is a correct `=`.
  **Exempt** too a right side whose name — `Y.` stripped, trailing spaces and `※n` dropped — is a live
  **画面項目名 in the same sheet's Ⅴ．画面項目定義**: the parenthesis is then part of the item's name (an
  input labelled after the 停止区分 `6:品目ｺｰﾄﾞ+製造ﾛｯﾄNo(部分一致)`), not the match mode of this row. The
  designer's answer (2026-10-06): `PXJCO128` `GXJC128A` `[135,24]`/`[136,24]` `A.製造ﾛｯﾄNo =
  Y.製造ﾛｯﾄNo(部分一致)` / `(部分一致)2` against Ⅴ `[477,5]`/`[478,5]` `製造ﾛｯﾄNo(部分一致)` / `…2` is not to be
  reported. The exemption covers d and f as well (my-review レビュー手順 「「部分一致」などのラベル」: a Ⅴ-defined name is
  not reported 「演算子が「=」でも」), so such a row is never a match-mode finding; for a, its parenthesis still counts as
  the match mode, so it is not an a finding either. `PSJCO304` `GSJC304A` `[138,24]`/`[139,24]` `A.製造ﾛｯﾄNo =
  Y.製造ﾛｯﾄNo(部分一致)` / `…2` (live `=`, red; only the old `1` is struck) against Ⅴ `[389,5]`/`[390,5]` is not reported.
  `PSJAO501`'s `実績表項目ID(前方一致)` is not a Ⅴ name (Ⅴ has `実績表項目ID`), so it stays a finding.
- **c. 名称/品名 search input not 部分一致.** (Test 品名-ID before 名称 — `KC品名` also ends in `名`.) Screen search
  inputs of 名称 type use `LIKE …(部分一致)` in 26 rows (13 programs); a `=` on a typed input is **中**, on a ComboBox
  **要確認** as in f (`PXJCO165` `GXJC165A` `[320,24]` ` =` (leading space) `A.作業機能名 = Y.作業機能名 ※7`, Ⅴ `[628]`
  ComboBox); a `LIKE …(前方一致)` is **要確認** (1: `PXJCO131` `GXJC131A` `[771,24]` `A.枠名 LIKE Y.枠名(前方一致)`). For **品名-ID** (`KC品名`/`IS品名`) the house
  is 27 部分一致 (20 programs) against 7 `=` (3 programs: `PSJCO403` `GSJC403A` `[369,26]`/`[476,26]`,
  `PSJCO404` `GSJC404A` `[270,25]`/`[345,25]`/`[618,24]`, `PXJCO128` `GXJC128A` `[313,24]`, `GXJC128B` `[206,24]`) —
  `=` is **要確認**, citing No.22, because `KC品名` behaves like an identifier here (upper-cased, `半英数記号`;
  see W1a/W1f) and an exact match may be deliberate.
- **d. code search input with `LIKE …(部分一致)` — 要確認.** No.22 says 前方一致; the corpus has none
  outside `図番`/`型番`, which always use 部分一致 (`PSJAO203` `GSJA203A` `[201]` `KC図番`, `PSJAO241`
  `GSJA241A` `[282]`/`[285]`, `PXJAO701` `GXJA701A` `[250]` `ﾓﾃﾞﾙNo/型番` — not findings). Judge the mode
  given for this row only — a footnote that lists several cases (`停止区分"6:品目ｺｰﾄﾞ+製造ﾛｯﾄNo(部分一致)"`)
  is not a 部分一致 on 品目ｺｰﾄﾞ.
- **e. Not an SQL operator — 低.** `=>` (15 rows, 10 sheets, 6 programs — all `A.停止日時 => ｼｽﾃﾑ日時` in
  the `(A.停止日時 = NULL OR …)` pair copied from one template — its `= NULL` half is `xlsx-db-column-check`
  S1 (`IS NULL`); W6e reports only the `=>` cell and S1 only the `= NULL` cell, each naming the other: `PSJAO241` `GSJA241B-基本情報` `[330,24]`,
  `PSJAO401` `GSJA401B` `[473,24]`, `PSJCO401`, `PSJCO402`, `PXJAO701` `GXJA701B` `[275,24]`, `PXJCO101`
  `GXJC101C` ×6). Report once per sheet, fix `>=`. Same for `=<`, `==` or a full-width `＝`/`＜` if met.
  A blank operator with both sides filled occurs 0 times; if you meet one it is 中.
- **f. Code search input with `=` — 中 on a TextBox; 要確認 for a code of 3 characters or fewer and for a ComboBox.**
  (my-review-skills チェック観点 「検索条件の演算子」: コード系は前方一致; 層No（3桁）のように短い項目は要確認 〔課題165-179〕;
  処置指示No（4桁）は前方一致でよい 〔回答 20261023 PSJCO304 No.67〕; aligned 2026-12-07 — until then this was not reported.)
  A screen search input (defined above) of code type compared with `=`: take the `Y.` item's Ⅴ 属性 and 桁数 (match by
  画面項目名; 桁数 from 項目定義.md when Ⅴ has `-`). When Ⅴ has the name twice — an input in the search-condition area and a
  Label in the list (層No, 製造ｵｰﾀﾞｰNo, 作業場ｺｰﾄﾞ on `PXJCO165`) — take the input. A **TextBox** of 4 or more characters is 中, whether or not a zoom sits
  beside it (34 of the 41 measured have one) — 処置指示No (4) included, since the answer makes 前方一致 right for it
  (`PSJCO208` `GSJC208A` `[182,24]` `A.処置指示No = Y.処置指示No ※1`, `[183,24]` 製造ｵｰﾀﾞｰNo; the ﾜｰｸﾌﾛｰ 申請者ｸﾞﾙｰﾌﾟID
  inputs filled by an F9 zoom, `PSJAO241` `[295]`-`[297]`, likewise). A TextBox of 3 or fewer (層No, 事業所ｺｰﾄﾞ) is 要確認 — a
  prefix of a 3-character code buys little (`PXJCO165` `GXJC165A` `[315,24]` `A.層No = Y.層No ※7`, `PSJCO404` `GSJC404A`
  `[1251,24]`/`[1253,24]` 依頼元/依頼先事業所ｺｰﾄﾞ). A **ComboBox** is 要確認 too — the value is picked whole, so the designer
  may well answer that `=` is right; say so in the line (層No 11 rows: `PSJCO304` `[123,24]`, `PSJCO403` `[430,26]`,
  `PSJCO405` `[551,26]`, `PXJCO128` `GXJC128A` `[149,24]` …; 作業工程GRP in `PSJCO403`/`405`; `PSJCO604` 棚卸部署ｺｰﾄﾞ/代表製品ｺｰﾄﾞ).
  Report one line per (sheet, item), listing every block that repeats the row (`PSJCO403` `GSJC403A` 製造ｵｰﾀﾞｰNo `[427,26]`/
  `[594,26]`/`[665,26]`/`[1364,26]` is one line). Not findings:
  - `LIKE …(前方一致)` or `LIKE Y.x || "%"` on any code, short ones included (19 rows on 工程GRP/集計GRP/単位ｺｰﾄﾞ), and
    処置指示No 前方一致 (`PSJCO304` `GSJC304A` `[140]`-`[142,24]`, `PXJCO128` `GXJC128A` `[133]`-`[135,24]`);
  - a numeric 入力可文字種 (`PSJAO501` `GSJA501A` `[171,24]` 改訂No, `数値(整数)正数`);
  - a left side cut by SUBSTR (b's exemption), and a right side whose parenthesis is part of a Ⅴ 画面項目名 (b's second
    exemption — `Y.製造ﾛｯﾄNo(部分一致)` against Ⅴ `製造ﾛｯﾄNo(部分一致)`; a plain `Y.作業者ｺｰﾄﾞ` is not exempt);
  - an explicit `(完全一致)` or a note saying the match is exact (`PSJAO704` `GSJA704I` `[117,24]`, `PXJCO128` `GXJC128B`
    `[336,24]`-`[338,24]` ※7 「処置指示Noは一致条件」);
  - a count over ﾛｯﾄ停止条件 inputs whose footnotes fix the match per 停止区分 (`PXJCO128` `GXJC128B` (5) `[323]`-`[328,24]`,
    ※8/※9);
  - a dependent lookup that uses the `Y.` value only to fetch another row (前工程加工手順ｺｰﾄﾞ取得, 層No取得, 加工手順構成取得:
    `PSJCO304` `[232]`, `PSJCO501` `GSJC501C` `[106]`/`[108]`, `PSJCO315` `[129]`);
  - a `Y.` item that is a Label/Hidden/ReadOnly in Ⅴ, or not in Ⅴ at all (the latter is internal consistency: `PSJCO404`
    `GSJC404A` `[368,26]`-`[374,26]`, rows that look copied from PSJCO403 — 要確認 there).
  Measured 2026-12-07 on the 129 books: 318 `LIKE …(前方一致)` code rows (45 programs) against 73 `=` on screen search
  inputs (25 programs: 48 TextBox in 20, 25 ComboBox in 9). As (sheet, item) lines: 29 中 and 6 要確認 on TextBoxes, 13
  要確認 on ComboBoxes — 1-2 per affected book; the most are `PSJCO404` (6) and `PSJAO241`/`PSJAO501`/`PSJCO504` (3).

**W6b — 結合の順序 (call-out).** Within one block (from its `参照ｴﾝﾃｨﾃｨ` to the next `参照ｴﾝﾃｨﾃｨ` at the
same or a smaller column), read the `結合条件` labels **at the block's own column** in row order —
a nested child block's labels are its own sequence — and take the join type from each label
(`INNER`, `LEFT`/`LEFT OUTER`). **Finding — 低: an `INNER JOIN` label after any `LEFT JOIN` label**;
report the first offending label with the block's sequence (`I L I`). **Skip an INNER join onto a
LEFT-joined alias** (`PSJCO309` `GSJC309A` `[623,5]` `結合条件 C3 INNER JOIN D1` where `C3` came in by LEFT
JOIN; `[958,4]` `B INNER JOIN A2` — 13 such labels, all `PSJCO309`): it cannot move above the join it
depends on — but keep reading the block, a later INNER on the driving alias still counts.
Measured: 51 of 414 join blocks mix both types; 38 comply, **13 violate (9 sheets, 7 programs)** —
`PSJAO203` `GSJA203B` `[480,4]` `(A INNER JOIN F)` after four LEFT, `PSJCO201` `GSJC201B` `[286,4]`
(`I L I L L L L`), `PSJCO307` `GSJC307B` `[205,5]`, `PSJCO604` `GSJC604D` `[65,4]`, `PXJCO122` `GXJC122A`
`[368,4]`, `PSJCO302` `GSJC302B` `[77,4]` whose INNER join is conditional
(`【(2).内外作区分="1"(外注)の場合、結合】` — still a finding; say the condition can move with it), and 7 in
`PSJCO309`: three blocks repeated on `GSJC309A`/`B`/`C` — `[661,5]`/`[204,4]`/`[203,4]` `A INNER JOIN E1`
after the skipped chained ones, `[829,5]`/`[372,4]`/`[371,4]` `(A INNER JOIN D)` — plus `GSJC309A` `[962,4]`
`(A1 INNER JOIN D1)`. A block repeated on several screens is one finding with the cells listed.
Also exempt: `結合条件(CONNECT BY)` (2), and a bare `結合条件` followed
by `なし` (3). Worth a separate line when you see it: a label joining the driving alias to itself
(`PXJCO122` `GXJC122A` `[368,4]` `結合条件(A INNER JOIN A)` with `A.管理No = A.管理No`) — the right alias is
wrong (中, a `design-doc-internal-consistency` matter, but report it here if nothing else will).
Joins described only inside an entity name (`作業場ﾏｽﾀ(万一ﾏｽﾀとの紐付け切れた時の為LEFT_JOIN)`) or in pasted
SQL samples are out of scope.

### W7 — ズーム名・ズームIDが 03.ｽﾞｰﾑ管理台帳 と一致 (my-review-skills 「ズーム名・IDが台帳と違う」; 回答 20261010 No.54/55)

Source: 「Ⅳ・Ⅴ・Ⅵ に書くズームの名前・ズームIDが `03.ｽﾞｰﾑ管理台帳*.xlsx` の名称・ID と完全に一致しているか」 (adopted
2026-10-17). Calibrated on the 122 工程管理 `PHASE1`-`PHASE3` workbooks (live text); re-derive every verdict.

**The ledger.** The prebuilt zoom list your prompt names; standalone, build it with
`python _shared/scripts/build_zoom_list.py <...\01_Doc\04_共通設計> <out.tsv>` (~12 s, zip only; `--check` for freshness).
It reads the visible `ｽﾞｰﾑ一覧*` sheets of `03.ｽﾞｰﾑ管理台帳.xlsx` (共通: `ｽﾞｰﾑ一覧【XJx】`/`【SJx】`), `…_基準情報.xlsx` and
`…_工程管理.xlsx` (個別: `ｽﾞｰﾑ一覧【XJ】`/`【SJ】`) — never `90_JAGUR各管理台帳\`, never the hidden `旧ｽﾞｰﾑ管理台帳(共通)` /
`ｽﾞｰﾑ一覧（共通、個別）` / `WORK…` sheets — finding the header by its `ｽﾞｰﾑID` label, live rows only (103 IDs, 128 rows in
2026-10). Rules for the dictionary:
- Live rows only: `ZSJA025` was `承認ﾛｰﾙｽﾞｰﾑ` (struck, 共通 `【SJx】` `[27]`) and is now `処置指示Noｽﾞｰﾑ（ﾘｯﾁ）` in `_工程管理`.
- An ID may have several live rows (the 共通 ledger repeats a changed row below the original, `改訂履歴No.n` in col 61) and
  several ledgers (`ZXJA018` is in all three). Accept any live `ｽﾞｰﾑ名称` of the ID. `ZXJA040` has two: `品目ｽﾞｰﾑ` `[30]` and
  `品目ｺｰﾄﾞｽﾞｰﾑ` `[31]` (changed 2024/1/9; the corpus uses the latter 42 times).
- Normalise full-/half-width parentheses and whitespace, including a line break inside the name
  (`ﾃｰﾌﾞﾙ一覧ｽﾞｰﾑ(汎用ﾏｽﾀ)⏎(ZSJA020)`).
- `ｽﾞｰﾑ名称` is the authority, not `表示名`: the ﾘｯﾁ twins share a 表示名 with their XJ twin (`ZSJA028` `品目詳細ｽﾞｰﾑ(ﾘｯﾁ)` /
  表示名 `品目詳細ｽﾞｰﾑ` = `ZXJA005`'s 名称; also `ZSJA029`/`ZXJA029`, `ZSJA025`/`ZXJA035`, `ZSJA046`/`ZXJA030`).
- Some names do not end in `ｽﾞｰﾑ` (`ZSJA040` `返品情報検索`, `ZSJA041` `出荷情報検索(ﾛｯﾄﾄﾚｰｽ)`), so never extract a name by
  "…ｽﾞｰﾑ(".

**Where zoom IDs appear.** Only in Ⅳ — 画面設計書 `Ⅳ．画面項目ｲﾍﾞﾝﾄ詳細` and 機能定義書 `Ⅳ．機能処理概要`. Ⅴ and Ⅵ carry the
**button** name (`品目ｺｰﾄﾞｽﾞｰﾑ` opening `品目詳細ｽﾞｰﾑ(ﾘｯﾁ)`), which is not the zoom's name and is not this rule. Three shapes:
- **(A) inline `名称(ID)`** in 処理内容 — `PSJAO203` `GSJA203A` `[369,20]` `KC品名ｽﾞｰﾑ(ZXJA006)を起動する` (607 in 78 books,
  592 exact).
- **(B) the `※1.ｽﾞｰﾑ起動ﾊﾟﾗﾒｰﾀ` table** — heading `①KC品名ｽﾞｰﾑ`, then `ｽﾞｰﾑID` | `ZXJA006` or `"ZXJA006"` (`GSJA203A`
  `[386]`-`[389]`; 285 in 57 books). The heading is the button name (`②停止指示者ｽﾞｰﾑ` → `ZXJA031` 作業者ｽﾞｰﾑ), so **never
  compare a table heading with the ledger name**.
- **(C) a heading `ID:名称`** (`PSJCO308` `GSJC308A` `[1049,5]` `① ZXJA030:工程ｽﾞｰﾑ`) — compare like (A).

**Findings.**
- **a. ID not in the ledger — 中.** 0 in the corpus.
- **b. Table ID ≠ the Ⅳ event's ID — 中.** For each (B) table, find the Ⅳ row whose 画面項目 equals the heading and compare
  its inline (A) ID: 223 agree, **5 disagree** — `PSJCO402` `GSJC402B` `[123,13]`/`[127,13]` `"ZSJA043"` (ﾃｰﾌﾟﾛｯﾄNoｽﾞｰﾑ)
  while Ⅳ `[118,24]`/`[119,24]` launches `加工部門ｺｰﾄﾞｽﾞｰﾑ(ZSJA032)`; the same in `PSJCO404` `GSJC404A` `[1649,13]`/`[1653,13]`
  (hidden rows — `【非表示】`); `PSJAO241` `GSJA241B-基本情報` `[1551,11]` `①KC品名ｽﾞｰﾑ` → `ZSJA035`. With no matching Ⅳ row
  (57), report only when the heading's subject plainly contradicts the ID's ledger name: `PSJCO403` `GSJC403A`
  `[1540,5]`/`[1542,13]` and `PSJCO404` `GSJC404A` `[1585,13]` — `作業場ｺｰﾄﾞｽﾞｰﾑ` with 引数 `G1).作業場ｺｰﾄﾞ` but `"ZXJA031"`
  (作業者ｽﾞｰﾑ; Ⅳ uses `作業場ｽﾞｰﾑ(ZXJA029)`) — 中. Qualified button names are not that (`停止指示者ｽﾞｰﾑ`→作業者ｽﾞｰﾑ,
  `送付先作業場ｽﾞｰﾑ`→`作業場(納品用)ｽﾞｰﾑ`, `加工期限通知先選択ｽﾞｰﾑ`→ｸﾞﾙｰﾌﾟ選択ｽﾞｰﾑ).
- **c. (A)/(C) name ≠ the ledger 名称 of its ID.** Judge by **suffix match** on the normalised text before `(ID)` (balanced
  parentheses kept: `品目詳細ｽﾞｰﾑ(ﾘｯﾁ)(ZSJA028)`): (1) if one of the ID's own live 名称 is a suffix, it agrees — a qualifier
  or sentence in front is not reported (`[513,23]` reads 「…画面.管理Noをもとにｵｰﾀﾞｰ工程属性ｽﾞｰﾑ」, `PSJCO306` `[589,24]`
  「"1"(有効のみ)をもとに資源ｽﾞｰﾑ」); (2) else if another ID's 名称 is a suffix (take the longest), the written name is that
  名称 — **中**; (3) else the written name is the text after the last `をもとに`/`、`/`。`/space — **低**.
  **中** when the written name is the 名称 of **another** ID — name or ID is wrong:
  `PSJCO204` `GSJC204A` `[638,20]` `管理Noｽﾞｰﾑ(ZSJA042)` (ledger `管理Noｽﾞｰﾑ(不良ﾛｯﾄ統合用)`; `管理Noｽﾞｰﾑ` is `ZXJA012`);
  `PXJCO123` `GXJC123A` `[513,23]` `ｵｰﾀﾞｰ工程属性ｽﾞｰﾑ(ZXJA034)` (`ZXJA011`'s name; ledger `ｵｰﾀﾞｰ工程属性(共通)ｽﾞｰﾑ`). **低**
  otherwise — give the ledger name: `PSJCO205` `GSJC205A` `[385,24]`/`[387,24]` `返品情報検索ｽﾞｰﾑ(ZSJA040)`; `PXJCO164`
  `GXJC164A` `[591,20]` `汎用GRPｽﾞｰﾑ(ZSJA021)` (→ `汎用工程GRPｽﾞｰﾑ`); `PXJCO122` `GXJC122A` `[638,20]`
  `ｵｰﾀﾞｰ工程属性ｽﾞｰﾑ(共通)(ZXJA034)`; `PSJCO308` `GSJC308A` `[1038,24]` `共通ｽﾞｰﾑ(焼成管理No一覧(ZSJA048))`. A name that
  matches only the ID's 表示名, while being its XJ twin's 名称, is 低, "add `(ﾘｯﾁ)`": `PSJCO309` `GSJC309A` `[1227,24]`
  `作業場ｽﾞｰﾑ(ZSJA029)`, `PSJAO401` `GSJA401A` `[267,20]` `処置指示Noｽﾞｰﾑ(ZSJA025)`. A qualifier prefix with the ledger name
  intact (`PXJCO161` `GXJC161B` `[1833,24]` `次工程作業場ｽﾞｰﾑ(ZXJA029)`) is not reported.
- **d. Placeholder `XXXXｽﾞｰﾑ(XXXXXXX)` — 中** (the zoom has not been chosen; the sheet's call-outs often ask the question,
  `PSJCO802` 「依頼元部門のｽﾞｰﾑは？」): 8 cells in 3 programs — `PSJCO802` `GSJC802A` `[140,24]`/`GSJC802B` `[225,24]`,
  `PSJCO805` `GSJC805A`/`B`/`C`/`E`/`F`, `PSJCOA06` `GSJCA06B` `[226,24]`. One line per program.
- **Not findings:** using only some of the ledger's 起動ﾊﾟﾗﾒｰﾀ/戻り値 (回答 20261010 No.54/55: `ﾃｰﾌﾟﾛｯﾄNoｽﾞｰﾑ(ZSJA043)` given
  only ﾃｰﾌﾟﾛｯﾄNo is normal); a GX screen calling a ZS zoom or the reverse (414 GS→ZX, 33 GX→ZS in the corpus); `ｽﾞｰﾑｲﾝ`/`ｱｳﾄ`,
  `F9:ｽﾞｰﾑ`, `ｽﾞｰﾑ画面で選択された値`, the 表示 `Z`, and edit masks such as `ZZZ9` (the ID regex is `Z[A-Z]{3}\d{3}`). The
  LinkLabel rule for Z programs themselves concerns the ledger's own design sheets — out of scope here.
Report b and d one line per sheet/program, c one line per sheet listing the cells. A zoom with no Ⅳ event at all stays
`design-doc-internal-consistency`'s finding.

### W8 — 他機能の名前は呼び出し先の機能定義書ファイル名どおり (課題152-1041・1046・1047・1050, 課題165-168)

Source: my-review-skills 「他の機能（ｻﾌﾞﾌﾟﾛ・画面・バッチ）の名前を書くときは、呼び出し先の機能定義書のファイル名
（`<機能ID>_<機能名>.xlsx` の機能名。例: `ﾛｯﾄ分割処理(ｻﾌﾞﾌﾟﾛ)`）と完全に一致させているか」 — abbreviations such as
`ﾛｯﾄ分割処理ｻﾌﾞﾌﾟﾛ` or `処置指示書発行(ｻﾌﾞﾌﾟﾛ)` are findings, and once one is found every occurrence (I/O関連図, 機能処理概要,
other sheets) is checked (adopted 2026-10-17). Calibrated on the 122 工程管理 books and validated on `PXJCO123`
(reproduced) and `PSJCO306` (no finding, none false); re-derive every verdict.

**The program list.** `機能ID → 機能名` from the **file names** of every workbook under `01_Doc\08_機能定義書` (all WGs), in
`build_screen_list.py`'s scope — the list your prompt names; standalone,
`python _shared/scripts/build_program_list.py <...\01_Doc\08_機能定義書> <out.tsv>` (~1 s, opens no workbook; 287 programs
in 2026-10; `DUP-ID`/`UNPARSED` lines are not findings). Name = the file name after the first `_` (04_品質管理 carries a
branch: `PXJDO101_010_規格登録` → key `PXJDO101_010`). `【共通】` is part of the name (`【共通】ﾀﾞｳﾝﾛｰﾄﾞ(PSJAO702)` is exact).

**Scope.** Live text of every design sheet (hidden ones too, findings 【非表示】 — except leftover/withdrawn hidden
sheets, `agent-guide.md`) plus its **shape text** (I/O関連図 and other drawings: the `<a:t>` runs of
`xl/drawings/drawingN.xml` for the sheet, struck runs dropped — map the sheet to its drawing as in check 13). Join a shape's
runs and compare after removing line breaks, spaces and full/half-width differences in parentheses (`ﾛｯﾄ分割処理⏎(ｻﾌﾞﾌﾟﾛ)` is
exact). Excluded:
`表紙`, `改訂履歴`, `画面ｲﾒｰｼﾞ`, `詳細設計*`, sheets whose name contains 参考, and the revision margin (col ≥ 100 — not col 59: ﾁｪｯｸ処理設計書 keeps
ﾁｪｯｸ詳細 in col 59 and ﾁｪｯｸ補足 in 86, and 更新条件表 side blocks run to 86). The program's **own** name in its header/表紙 is
not this rule (`naming-standard-compliance`); its own Ⅴ．ﾌﾟﾛｸﾞﾗﾑ構成 row is, as e below.

**Reference shapes and findings.**
- **a. ID-anchored — `名称(ID)` / `【ID_名称】` / an ID cell followed by a name cell** (316 exact). Compare the adjacent name
  with the list name for that ID; prefix and suffix matches count as exact (`…をｾｯﾄしﾛｯﾄｶｰﾄﾞ発行(ｻﾌﾞﾌﾟﾛ)(SXJCB141)` — the name
  ends at the `(`; `【SXJCB122_ﾛｯﾄ分割処理(ｻﾌﾞﾌﾟﾛ)】参照` — it starts after the `_`). Strip a leading step number (`3-1)`,
  `(4)`, `②`) first. A different name with the right ID is **低** (the reader can still find the callee); group per sheet
  and callee, listing the cells. Measured: 28 cells in 10 programs — `PXJCO122` `[58,4]` `ﾛｯﾄ分割処理ｻﾌﾞﾌﾟﾛ(SXJCB122)`, the same
  in `PXJCO123` `[75,4]`/`[183,21]`/`[392,5]`, `PSJCO307` `[307,19]`, `PSJCO308` `[353,5]`, `PXJCO161` `[419,5]`/`[628,6]`/
  `[776,19]`; `ﾛｯﾄ統合処理ｻﾌﾞﾌﾟﾛ(SXJCB123)` ×6 in `PXJCO123`; `実績表項目ﾃﾞｰﾀ作成(処理)ｻﾌﾞﾌﾟﾛ(SXJCB178)` (file:
  `実績表ﾃﾞｰﾀ作成処理(ｻﾌﾞﾌﾟﾛ)`) in `PXJCO123` `[168,4]`/`[336,4]`/`[407,5]`/`[32,16]` and `PXJCO124` `[139,4]`/`[36,15]`, where a
  struck `ﾁｪｯｸｼｰﾄ` shows a half-finished rename — say so; `処置指示書発行(ｻﾌﾞﾌﾟﾛ)(SXJCB147)` in `PXJCO129` `GXJC129A` `[507,24]`,
  `PXJCO130` `GXJC130A` `[211,20]`, and `PXJCO123` `[30,16]` 「【SXJCB147_処置指示書発行】参照」 (no `(ｻﾌﾞﾌﾟﾛ)`); `ﾛｯﾄｶｰﾄﾞ発行ｻﾌﾞﾌﾟﾛ` `PSJAO401` `[146,5]`/`[314,5]`;
  `識別ｶｰﾄﾞ(共通)発行ｻﾌﾞﾌﾟﾛ` `PXJCO161` `[942,5]`; `PXJCB101` `[23,16]` `実績表ﾃﾞｰﾀ作成処理` (no `(ｻﾌﾞﾌﾟﾛ)`).
- **b. ID not in the list.** **中** when it is a typo or truncation — give the candidate found by name: `PSJCO201` `GSJC201B`
  `[435,24]` `識別ｶｰﾄﾞ(共通)発行(ｻﾌﾞﾌﾟﾛ)(SSJCB5072)` → `SSJCB507`; `PSJCO504` `[16,3]` `(PXJCO20)送品案内入力` → `PSJCO501`.
  **要確認** when no 機能定義書 exists yet: `SXJCB184` `QA判定実績登録(ｻﾌﾞﾌﾟﾛ)` in `PXJCO161` `[38,4]`/`[810,5]` and `PXJCO904`
  `[143,4]`/`GXJC904A` `[609,24]`.
- **c. No ID, but marked as a program — `Xｻﾌﾞﾌﾟﾛ`, `X(ｻﾌﾞﾌﾟﾛ)`, `X(ﾊﾞｯﾁ)`.** Normalise both sides by deleting `【共通】`,
  `(ｻﾌﾞﾌﾟﾛ)`, `ｻﾌﾞﾌﾟﾛ`, `(ﾊﾞｯﾁ[処理])`, `処理`, `ﾃﾞｰﾀ`, `書`, `項目`, `ﾏｽﾀ`. A text whose normalised form equals a listed name's
  while the text itself differs is **低**, with the exact name: `PSJCO201` `[94,17]`/`PSJCO203` `[85,17]` `ﾛｯﾄ作成ｻﾌﾞﾌﾟﾛ`;
  `PSJCO308` `[543,6]` `ﾛｯﾄ分割ｻﾌﾞﾌﾟﾛ`; `PXJCO161` 更新条件表 `TXJCD204` `[34,2]`/`[35,2]`, `TXJCM007` `[55,2]`/`[56,2]`/`[108,2]`/
  `[109,2]`, `TXJCM057`, `TXJCM058` (one line per sheet); `PXJCO123` `[284,4]` 「(ﾛｯﾄ統合ｻﾌﾞﾌﾟﾛで実行)」, `[309,8]`/`[333,8]`
  「(ﾛｯﾄ分割処理ｻﾌﾞﾌﾟﾛにて更新)」 (a mark inside a sentence counts); I/O関連図 `PXJCO123` shapes `実績表項目⏎作成処理⏎(ｻﾌﾞﾌﾟﾛ)`.
  Match a `ｻﾌﾞﾌﾟﾛ`-marked text only against `S…B` IDs and a `(ﾊﾞｯﾁ)`-marked one only against `…B` IDs, never against the
  program's own ID (`PXJCO123`'s own name normalises to `ﾛｯﾄ統合` too). A normalised form one character away from a listed
  name (a dropped or wrong kana, a missing ﾞ/ﾟ) is **低 (誤記)** with the exact name: `PXJCO123` `GXJC123A` `[491,23]`
  `ﾛｯﾄｶｰﾄ発行(ｻﾌﾞﾌﾟﾛ)` → `ﾛｯﾄｶｰﾄﾞ発行(ｻﾌﾞﾌﾟﾛ)`. Do **not**
  run this name-only matching on unmarked words: it fires on process and data words (`ﾛｯﾄ分割処理に関しては`,
  `処置指示発行ﾃﾞｰﾀﾏｽﾀ`, `流動停止`, `仕掛在庫照会ﾃﾞｰﾀ` — several hundred false hits).
- **d. The callee's own header disagrees with its file name — 要確認, reported here** (naming checks only the
  program under review): `PXJCB101`/`PXJCB102` `[4,15]` 「製造ｵｰﾀﾞｰ反映(ﾊﾞｯﾁ処理)」/「製造ｵｰﾀﾞｰ完了処理(ﾊﾞｯﾁ処理)」;
  callers copying it are the same line, not a separate finding.
- **Not this rule:** `…画面(PID)` (`着手入力画面(PXJCO904)` — W5's); an item list keyed by the callee (`PXJCO163` `GXJC163B`
  `[964,5]`-`[975,5]` `作業場ｺｰﾄﾞ(PXJCO161情報)`); generic words (`帳票出力ｻﾌﾞﾌﾟﾛ`, a bare `ｻﾌﾞﾌﾟﾛ`, `ﾊﾞｯﾁ処理(PSJCB903)`); a name
  used as a modifier inside a longer noun (`(23)処置指示発行ｻﾌﾞﾌﾟﾛ呼出処理無効ﾌﾗｸﾞ取得`).
- **e. The program's own name with another program's ID — 中** (a stale copy-source ID in Ⅴ．ﾌﾟﾛｸﾞﾗﾑ構成, reported
  here as 「Ⅴ．ﾌﾟﾛｸﾞﾗﾑ構成の機能IDが流用元のまま」): `PSJCO401` `[103,5]` `PSJAO401 | 社内加工単価登録`, `PSJCO405` `[168,5]`
  `PSJAO405`, `PXJCB131` `[145,5]` `PXJBO131`, `SXJCB123` `[161,5]` `SXJCO123`, `PSJCB807` sheet `機能定義書(PSJCB802)`
  `[139,5]`.

### W9 — 工程管理の並び順 (数量・ﾛｯﾄ・ｿｰﾄ) (my-review-skills チェック観点 「工程管理で決まっている並び順か」; 回答 20261006 No.85/98/99, 20261010 No.76; adopted 2026-10-28)

Source: 「数量は ｼｰﾄ数→作業基板数→基板数→個数、ﾛｯﾄは ﾃｰﾌﾟﾛｯﾄNo→製造ﾛｯﾄNo→管理No、ｿｰﾄは大きい単位から KC品名→品目ｺｰﾄﾞ→ﾃｰﾌﾟﾛｯﾄNo→
製造ﾛｯﾄNo→管理No」, applied to Ⅴ, Ⅲ 取得項目, ﾁｪｯｸ, ﾌｧｲﾙ出力, 帳票 and ｻﾌﾞﾌﾟﾛ引数 — except that a ﾌｧｲﾙ出力仕様書 table and a
取得項目 list that feeds a 明細 area follow that area's Ⅴ order (No.85/98/99), and a ｿｰﾄ順 of 管理No alone is never a
finding (No.76). Calibrated 2026-10-28 on the 121 工程管理 PHASE1-3 workbooks (live text); re-derive every verdict.

**What is a list.** A Ⅴ area (each `属性` header row; items = numeric No. in col 3; name = the 画面項目名 column, W1's
parse); a 取得項目 table (No. in the label column, name two columns right — 画面設計書 Ⅲ, ﾁｪｯｸ処理設計書 Ⅱ, 機能定義書,
帳票設計書 Ⅰ, ﾌｧｲﾙ出力仕様書 Ⅰ; some books put a `No.` header row above it, `PSJCO311` `[157,4]` — it is not the end of the
table); a ﾌｧｲﾙ出力仕様書/帳票設計書 table under a `No.`/`出力項目名` header; a 機能定義書 table whose
header has `名前` and `引数名`; a `ｿｰﾄ順` list. **Not a list for W9: 更新条件表 項目名** — it copies the ﾃｰﾌﾞﾙﾚｲｱｳﾄ column
order (286 of 319 lists read 個数→基板数→作業基板数→ｼｰﾄ数 and 管理No→ﾃｰﾌﾟﾛｯﾄNo→製造ﾛｯﾄNo; the complying and the deviating
lists never share a table ID), so it is judged against the layout (`update-condition-completeness` C1), never here.
A Ⅵ area is not judged by W9 at all: it repeats its Ⅴ area, and a Ⅵ order that differs from Ⅴ is
`design-doc-internal-consistency` check 5's item-set/order comparison (2 in the corpus — `PXJCO122` `GXJC122A` Ⅵ G4 `[1120]`
against Ⅴ G4 `[938]`; `PXJCO904` `GXJC904A` G1 `[643]`). W9's fix on a Ⅴ area carries the Ⅵ area with it. **Search
conditions (検索条件 tables) are out of scope** even though designers do order them (`PSJCO311` `GSJC311A` `[196]`-`[201]`).

**a. 数量 — 低.** Classify a name by `作業基板…数` > `基板…数` > `ｼｰﾄ…数` > `個数`/`個片…数` (`作業基板処理数`, `子ｼｰﾄ数`,
`処理数(基板数)`, `仕掛数(個片)` all count; `…取数` and a slash/もしくは-joined series naming several units —
`不良数(ｼｰﾄ数/作業基板数/基板数/個数)`, 604 cells — are one item of no kind; `処理数`, `子数`, `作業数` carry no unit word and
are not classified — read them by hand when the list has them: `PXJCO161` `GXJC161B` Ⅴ `[2078]`-`[2081]` 処理数→基板処理数→
作業基板処理数→ｼｰﾄ処理数, ﾁｪｯｸ `[46,3]` `処理数(作業数)` = 作業基板). Take the kinds in order of first occurrence and require
ｼｰﾄ→作業基板→基板→個数; a list with one kind is skipped. Measured: Ⅴ 52 of 70 areas comply, **18 do not (11 books)** — the
DB column order 個数→基板数→作業基板数→ｼｰﾄ数 (8: `PSJCO201` `GSJC201A` `[940,3]`, `PXJCO121` `GXJC121A` `[841,3]`, `PXJCO122`
`GXJC122A` `[845,3]`, `PXJCO123` `GXJC123A` `[580,3]`/`[688,3]`, `PXJCO130` `GXJC130C` `[236,3]`, `PSJCO204` `GSJC204A` `[835,3]`),
作業基板数 appended after the switched 基板数/ｼｰﾄ数 (`PXJCO152` `GXJC152A` `[609,3]`/`[677,3]`/`[723,3]` 個数→基板数※1→ｼｰﾄ数※1→
作業基板数※1), 基板/作業基板 swapped (`PXJCO122` `[819,3]` G2, `PSJCO311` `GSJC311A` `[628,3]`), `PSJCO204` `[778,3]`/`[806,3]`
作業基板→基板→個片→ｼｰﾄ, `PXJCO125` `GXJC125A` `[466,3]` 個数→ｼｰﾄ数→作業基板数→基板数. The switched-display items
(課題152-1065: one of 個数/基板数/ｼｰﾄ数/作業基板数 shown at a time, `※n` note) are judged like any other row — in the corpus
they are where the order breaks, not a reason to skip; when the always-shown unit is deliberately placed first and the
switched ones follow (`GXJC122A` G3 `[845]` 分割前個数 then ※8 基板数/作業基板数/ｼｰﾄ数), say so and grade 要確認. A sequence of Hidden rows only (`PXJCO161` `GXJC161B` G1
`[2073]`-`[2076]`) is 要確認. 取得項目: 57 of 96 comply; **33 do not (12 books)**, 21 of them the same DB order from a
one-row 移動ﾛｯﾄ fetch (`PXJCO125` `GXJC125A` `[134,4]`/`[178,4]`/`[221,4]`/`[268,4]`, `PXJCO161` `GXJC161A` `[149,5]`/`[212,5]`/
`[291,5]`, `PXJCO129` `GXJC129B` `[108,4]`), others `PSJCO509` `GSJC509B` `[61,4]`/`[124,4]` ｼｰﾄ→基板→個数→作業基板, `PXJCO163`
`GXJC163A` `[68,4]` 個数→ｼｰﾄ→作業基板→基板, `PXJCO124` `GXJC124A` `[588,4]`/`[666,4]`/`[740,4]`; ﾁｪｯｸ処理設計書 2 of 4
(`PSJCO305` `GSJC305A` `[57,4]`, `PXJCO161` `GXJC161B` `[999,4]`). **The 明細 exception** ("明細 area" here = an area of repeating rows, `(1-N)` items — not W1c's wider
title-based class; `GXJC122A` G3 明細表示領域 shows one lot and is not one): find which Ⅴ area the block feeds by its
`(n)`/`(n)①` references in the area's **初期値 and 説明 columns** (`(13).ｼｰﾄ数` `[825,36]`; `実行ﾎﾞﾀﾝ押下時：(22).ｼｰﾄ数`
`[943,43]`; `検索時：(6)③.ｼｰﾄ処理数` on `PSJCO311` — a UNION/合成 block such as `(6)③` has no table of its own, so expand it to
its child blocks `(6)①`/`(6)②`), or a `※n` beside the area; only when no reference resolves, compare with every repeating
area of the same sheet. If the 取得項目 kinds equal the fed area's kinds, do not report (6 lists: `PXJCO122` `GXJC122A`
`[331,4]`/`[387,4]` = G2 `[819]`, `[567,4]` = G4 `[938]`, `PSJCO204` `GSJC204A` `[238,4]`/`[395,4]`/`[510,4]`; `PSJCO311`
`[156,4]`/`[226,4]`/`[365,4]` = G2 `[628]`); if they differ from the fed area (or from every repeating area when none
resolves), report once naming the Ⅴ order (`PXJCO904` `GXJC904A` `[107,5]` 個数→基板→作業基板→ｼｰﾄ against G1 `[643]`; `PXJCO161` `GXJC161B`
`[820,4]` 子数→子作業基板数→子基板数→子ｼｰﾄ数). ﾌｧｲﾙ出力仕様書: 37 of 43 ﾍｯﾀﾞｰ/明細 tables comply, **0 findings** — the 2
out-of-rule tables equal a 明細 area of the book's 画面設計書 (`PSJCO311` `FSJC015` `[32,5]`/`[70,5]` = `GSJC311A` `[628]`; the
area is found by the file table's `※n` pointing at a screen item, `FSJC015` `[100,5]` → G2 No.23, or by item names equal to
the area's).
帳票設計書 (no exception): 19 of 24 print tables comply; `PXJCO164` `RXJC011A` `[201,5]`/`RXJC011B` `[210,5]` 工程別小計 in DB
order while the same report's 明細 and the screen are in rule order — **中** (the sub-total columns will not line up with
the detail); `SSJCB507` `RSJC006` `[85,5]`, `SXJCB147` `RXJC042` `[163,5]`/`[183,5]` (Excel template cell order) 低; 帳票
取得項目 12 of 19 (`SXJCB141` `RXJC029` `[80,4]` … all DB order). ｻﾌﾞﾌﾟﾛ引数: 11 of 18 comply; the 7 in DB order are one
signature — `SXJCB121` 機能定義書 `[69,5]` 個数(1-N)→基板数→作業基板数→ｼｰﾄ数, copied by its callers `PSJCO201` `[95,5]`,
`PSJCO203` `[86,5]`, `PXJCO121` `[84,5]`, `PXJCO123` `[211,5]`, `PXJCO152` `[197,5]` — report once per program as 要確認 and
say the callers move together.

**b. 作業基板数の漏れ — 要確認.** ｼｰﾄ and 基板 present, 作業基板 absent: 0 Ⅴ areas; `PSJCB303` 機能定義書 `[174,4]` ｼｰﾄ数→基板数;
`PSJCO604` `FSJC045` `[32,5]`/`[74,5]` ｼｰﾄ数→基板数→個数 while its screen `GSJC604B` `[128]`-`[131]` fetches all four. 基板数
written for 作業基板数 (取り違え) cannot be measured by name — read the 取得内容/初期値 beside a swapped pair.

**c. ﾛｯﾄ — 低.** The literal order is not what the books do: 管理No is the key and comes first in 57 Ⅴ areas, 55 取得項目
lists and 38 ﾌｧｲﾙ出力 tables (管理No→ﾃｰﾌﾟﾛｯﾄNo→製造ﾛｯﾄNo) — never report its position. Judge only **ﾃｰﾌﾟﾛｯﾄNo before
製造ﾛｯﾄNo, and 製造ﾛｯﾄNo2 right after 製造ﾛｯﾄNo** (adjacent in every Ⅴ/取得項目/ﾌｧｲﾙ出力 list where both occur; only
更新条件表 appends it after 管理No, a layout matter). Exact names after stripping `(1-N)`/`(FROM)`/`※n` — `前工程管理No`,
`子管理No`, `親管理No`, `投入ﾛｯﾄNo` are other entities. Measured: 518 of 537 lists comply, 13 do not outside 更新条件表 (7
books): `PSJCB315` writes 製造ﾛｯﾄNo→ﾃｰﾌﾟﾛｯﾄNo→管理No throughout (機能定義書 `[117,4]`/`[279,4]`/`[344,4]`, `FSJC062`
`[68,5]`/`[105,5]`, its own table `TSJCV502`) — one 要確認 line; `PXJCO124` `GXJC124A` `[211,4]`/`[588,4]`/`[666,4]`/`[740,4]`,
`PXJCO163` `GXJC163B` `[947,3]`/`[90,4]`, `PSJCO302` `GSJC302A` `[564,3]`, `PSJCO307` `GSJC307B` `[739,3]`, `SXJCB141`
`RXJC033_確認用` `[107,5]`.

**d. ｿｰﾄ順 — 低.** Keys read from `alias.name` (a function around it is fine); require a non-decreasing unit over
KC品名 < 品目ｺｰﾄﾞ < ﾃｰﾌﾟﾛｯﾄNo < 製造ﾛｯﾄNo (= 製造ﾛｯﾄNo2) < 管理No; every other column (dates, 作業場ｺｰﾄﾞ, 層No, 枝番, SEQ,
工程No) is ignored — they are not key kinds. Skip a list
with one key kind — 27 of the 46 keyed 画面設計書 lists are 管理No alone (No.76), 15 more are one key. Measured: 14 of 19
comply; findings `PSJCO504` `GSJC504B` `[269,4]` 品目ｺｰﾄﾞ→KC品名→製造ﾛｯﾄNo→ﾃｰﾌﾟﾛｯﾄNo→管理No (two inversions), `PXJCO101`
`GXJC101A` `[274,4]` 品目ｺｰﾄﾞ→KC品名. 要確認, not 低: a sub-query that groups by one lot key (`PSJCO303` `GSJC303A` `[450,4]`
ﾃｰﾌﾟﾛｯﾄNo→品目ｺｰﾄﾞ, `[503,4]` 製造ﾛｯﾄNo→品目ｺｰﾄﾞ) and a list that enumerates user-selectable keys (`PXJCO121` `GXJC121B`
`[105,4]` `画面.並び替え=…の場合はｿｰﾄ順先頭にする`). 帳票 ｿｰﾄ順: 8 of 8 comply. Whether a ｿｰﾄ順 makes the order unique is
`xlsx-db-column-check` S12, not this.

**Report** one line per list (sheet, the header/label cell, the observed order, the expected one); a DB-order sequence
repeated in several blocks of one sheet is one line listing the cells. Severity: 低 unless a sub-case above says
otherwise — 中 only for the 帳票 sub-total case, 要確認 for Hidden-only sequences, the ｻﾌﾞﾌﾟﾛ signature, the deliberate
always-shown-first layout, and anything judged against the designer's intent rather than the text.

### W10 — 書きかけ・旧用語・用語の統一 (my-review-skills 〔項目3〕〔汎用〕, call-outs 機能定義書 列35/行57, 画面設計書 列81/行209, ﾁｪｯｸ処理設計書 列13/行28; adopted 2026-10-28)

Measured 2026-10-28 over the 121 工程管理 PHASE1-3 books (1,571 live sheets; 詳細設計*/画面ｲﾒｰｼﾞ/参考 sheets and
the revision margin (col ≥ 100, as in W2/W6/W8) left out — a memo there is never a finding). Scope: every live cell of a design
sheet; 表紙 is naming's. Hidden rows follow `agent-guide.md`: a hidden block that is an old copy of a whole section is
`design-doc-internal-consistency`'s one 「Hidden leftovers」 line and W10 does not repeat its cells (`PSJCO404` `GSJC404A`
rows 711-1288 and 1625-1634 are such copies); a placeholder in a hidden row of a live section is reported with 【非表示】.
Re-derive every verdict; the cells below are the calibration.

**W10a — 書きかけの記号 — 中.** A placeholder left in a design cell:
- **A cell that is only `？`/`?`** — 69 cells in 8 books, every one real; 64 are Ⅴ 桁数 (col 23) beside a
  `XXXXXXX` 画面項目ID: `PSJCO801` `GSJC801B` `[222,23]`-`[271,23]` (31), `PSJCOA09` `GSJCA09A/C/D/F` (12), `PSJCOA06`
  (9), `PSJCO805` (6), `PSJCO802` (4), `PSJAO202` `GXJA202B` `[130,23]`/`[139,23]`; `PSJCOB07` 機能定義書 `[38,5]`/`[38,11]`
  `？？？` in Ⅲ; `SSJCBA06` 帳票設計書 `RSJC017/018/019` `[51,18]`. One line per sheet listing the cells.
- **An `X`-run standing for an ID or a reference** — `画面(XXX)に遷移する` (`PSJCO805` `GSJC805A` `[162,24]`),
  `【更新条件表(XXXXXXXX)】参照` and the untouched batch template `(2)XXXXXX`/`①XXXXX`/`1)XXXXXX`/`(XX).(XX)で取得した
  ﾃﾞｰﾀをXXXXXXXに更新する。` (`PSJCB802`, `PSJCB807`, `PSJCBA07`, `PSJCBB05`, `PSJCBB08` 機能定義書 `[93-95]`/`[114-115]`),
  `(XX).XXXX` / `検索時：(XX).XXXX` in Ⅴ 説明 (`PSJCO802` `GSJC802A` `[174,43]`-`[232,43]`, 15 cells), `【更新条件表(XXXXXXX)】`
  (`PSJCO404` `GSJC404A` `[1629,24]`), `"XXXXXXXX"` as a 利用機能ID (`PSJCO607` `GSJC607A` `[137,5]`/`[157,24]`, ﾁｪｯｸ
  `[25,59]`), `XXX-999999` in an ｴﾗｰｺｰﾄﾞ column (`PSJCOB07` ﾁｪｯｸ `[19,53]`/`[57,53]`), a table ID with `XXX` for its number in a
  参照ｴﾝﾃｨﾃｨ cell (`TSJCDXXX:社内加工(出荷)` — `PSJCO404` `GSJC404A` `[1219,14]`, in a hidden old copy, so there it is the
  Hidden-leftovers line, not W10a).
- **Not findings:** the 画面項目ID column (col 54 `XXXXXXX`, 624 cells — the house placeholder for an ID not yet issued; naming step 5
  only treats it as not-developer content; W1b reports it on a 共通 button, no other check does); the 表示形式 column
  (col 25 `XXX`/`ZZ9`, a 桁見本); an `X`-run inside quotes in SQL (`NVL(A1.事業所ｺｰﾄﾞ,'XXXXXXXXXX')` `PSJCO504`); a
  substitution explanation (`画面のﾀｲﾄﾙの(XXXX)になる` `PSJCO403` `[80,3]`); `ｼｽﾃﾑ共通設計書.区分名称.XXXX 参照`; a
  帳票ｲﾒｰｼﾞ table of `XXXXXX` (`PXJCO122` `GXJC122A` `[757-779]`); `XXXXｽﾞｰﾑ(XXXXXXX)` (W7d); `xx` as a variable in
  prose (`PSJCO308` `[1581,4]` `完了後xxで検索`).
- **A question left in a design cell — 要確認.** A `？`-ending sentence that is not a confirm message (exclude
  `か？`/`ですか？`/`ますか？` — 805 of the 825 `?`+Japanese hits are message texts): `PSJCOA09` `GSJCA09D` `[167,11]`
  `親 or 空白？` is the only one on a design sheet; the other 19 sit on memo sheets (`(補足)…`, `QA188-No.2`,
  `step1step2`, `帳票ｲﾒｰｼﾞ_…`), which are not reviewed.
- **Not scanned:** `TBD` (0 hits), `未定` (2, both the business word `客先未定`), `PH\d で/以降` (0 in the body, 257
  margin memos), `(導入|削除|対応|実装|検討)予定` / `保留(中|とする|にする|します|とします)` (1 each, both legitimate: `全数保留とする場合`
  `PXJCO161` `GXJC161B` `[144,40]`; a bare `予定` matches 予定金額/予定日 ~60 times on `PSJCO404` alone — never grep it).
  my-review-skills' 未決の記載 pattern fires only on revision memos and the business word 保留 here; if one of
  these does appear in a design cell as a note to self (`PH3で削除予定`), it is 要確認.

**W10b — 旧用語の残存 — 低.** A term the corpus's own 改訂履歴 shows renamed and that is still live in a design
cell. One line per sheet, the fix being the new term:
- `製品輸送中ﾃｰﾌﾞﾙ` → `製品輸送状況` — 28 cells in 17 books, all the ﾁｪｯｸ処理設計書 col 14 note 「…製品輸送中ﾃｰﾌﾞﾙにて
  ﾃﾞｰﾀが取得…」 (`PXJCO121` `GXJC121A` `[124,14]`, `PXJCO125` `GXJC125A` `[37,14]`, `PSJCO201` `GSJC201A` `[39,14]`).
  Evidence: `PXJCO121` 表紙 `[86,25]` 「ﾃｰﾌﾞﾙ名変更：TSJCD504_製品輸送中→製品輸送状況」, and Ⅲ names TSJCD504
  `製品輸送状況` in all 10 books that list it. `製品輸送中ﾁｪｯｸ` (the 工程管理共通ﾙｰﾙ check name) is not this.
- `ﾛｸﾞｲﾝ画面.<項目>` → `ﾛｸﾞｲﾝ情報.<項目>` — 16 cells in 6 books (`PXJCO101` ﾁｪｯｸ `GXJC101C` `[22,59]`, `PSJCO201`
  `GSJC201B` `[41,59]`, `PSJCO803` `[30,59]`; `PSJAO203` 表紙 `[120,25]` 「誤記修正：ﾛｸﾞｲﾝ画面→ﾛｸﾞｲﾝ情報」); `ﾛｸﾞｲﾝ.<項目>`
  in prose (11, `PSJAO401`/`PSJAO241` col 59 — never the ﾁｪｯｸ項目 column, col 3, where it is the house form, W10d) is the same line — `ﾛｸﾞｲﾝ情報.` is the house form in prose (2,491
  cells). The ﾁｪｯｸ項目 column is the one exception (W10d).
- `停止単位` → `停止区分` — 0 live (the 15 margin memos `PXJCO128` `GXJC128B` `[570-583,106]` record the fix); keep it
  in the list, expect no hits. Other renames the 改訂履歴 record (`廃棄→破棄` `PXJCO101` `[128,25]`, `枝番手入力ﾌﾗｸﾞ→
  枝番採番区分` `PSJCO201` `[373,25]`, `承認状態→承認区分` `PXJCB101` `[51,25]`) were not measured — report one only with
  the 改訂履歴 line that proves the rename.

**W10c — ﾕｰｻﾞｰID は 作業者ｺｰﾄﾞ — 低 (中 when it is a 検索条件 or an update value).** `ﾛｸﾞｲﾝ情報.ﾕｰｻﾞｰID` /
`ﾛｸﾞｲﾝ.ﾕｰｻﾞｰID` as the operator's identity (evidence `PXJAO233` 表紙 `[71,27]` 「ﾛｸﾞｲﾝ情報.ﾕｰｻﾞｰID→ﾛｸﾞｲﾝ情報.作業者ｺｰﾄﾞに
変更」): 10 cells in 9 books — 画面設計書 Ⅲ 検索条件 col 15 `PSJAO241` `GSJA241A` `[136,15]`, `PSJCO303` `GSJC303A`
`[167,15]`, `PXJCO131` `GXJC131A` `[90,15]`, `PXJCO164` `GXJC164A` `[81,15]`, `PSJCO204` `GSJC204A` `[123,15]`, `PSJCO208`
`GSJC208A` `[50,15]`, `PSJCO601` `GSJC601A` `[40,14]`, `PXJCO165` `GXJC165A` `[67,15]`; `PSJCO302` 機能定義書 `[73,21]`.
**Not findings** (405 cells): `ﾕｰｻﾞｰID` as a table column or an argument — TXJAM100 更新条件表 `[26,4]`, `A.ﾕｰｻﾞｰID`
取得項目, the ﾜｰｸﾌﾛｰ programs (`PSJAO704`/`702`/`241`), ｻﾌﾞﾌﾟﾛ 引数 (`PXJCB101` `[80,21]`), `受注残登録ﾕｰｻﾞｰID`; and the
fallback note 「作業者ｺｰﾄﾞがNULLの場合はﾕｰｻﾞID」 (33 cells, `PSJCO201` TXJAM100 `[16,36]` — at most a 低 spelling line
for `ﾕｰｻﾞID`). Match `ﾛｸﾞｲﾝ(情報)?\.ﾕｰｻﾞｰID` only; a bare `ﾕｰｻﾞｰID` is not scanned.

**W10d — ﾁｪｯｸ処理設計書のﾁｪｯｸ項目列は「ﾛｸﾞｲﾝ.作業者ｺｰﾄﾞ」 — 低.** In the ﾁｪｯｸ項目 column (col 3) the house form is
`ﾛｸﾞｲﾝ.作業者ｺｰﾄﾞ` (216 cells, 43 books); `ﾛｸﾞｲﾝ情報.作業者ｺｰﾄﾞ` there is the finding — `PSJCO203` `GSJC203A` `[18,3]`/
`[75,3]`, the only two. In prose (col 14/59/86) and on every other sheet the form is the reverse (`ﾛｸﾞｲﾝ情報.`, 330
cells in 87 books): never report `ﾛｸﾞｲﾝ情報.作業者ｺｰﾄﾞ` in a sentence.

**W10e — 列見出し「ﾘｿｰｽID」 — 低.** Header rows only (the row holding `属性`/`画面項目名`/`画面項目ID` labels): a 画面設計書
Ⅳ/Ⅴ header row whose col 54 label is `ﾘｿｰｽID` or `画面ID` instead of `画面項目ID`, or an extra `ﾘｿｰｽID` label in col 58
beside col 54's `画面項目ID`, is a copy-source template leftover (〔PH2-879〕; W10 owns it — internal-consistency's leftover rules are about content,
not labels): `PXJCO123` `GXJC123A` `[486,58]`/`[507,58]`/`[532,58]` — the only screen-design hits; one line per sheet.
`画面ID` as a *value* (an argument name, a 更新ﾌﾟﾛｸﾞﾗﾑID value, `(2)画面表示件数`'s parameter — `PSJCO404` 更新条件表 `[21,18]`,
機能定義書 `[114,7]`, `GSJC404A` `[69,6]`) is never this.
A 帳票設計書 Ⅱ header row reading `ﾘｿｰｽID` at col 54 (`PXJCO164` `RXJC011A` `[155,54]`…, 8 cells) is the report
template's own heading — not this rule. 更新条件表: 0, and the Ⅵ 区分表's `ﾘｿｰｽID` (col 57) is its proper heading.

**Not ported (measured, left out):** 「かつ」「または」 without brackets (call-out 画面設計書 列43/行384) — 122 cells in 25
books, and ≥90% read one way (a value list `＝0または未入力、かつ…` 33, numbered `1)かつ3)または` 10, split across lines
or brackets 47; designers' answer 2026-10-06 No.61). The ≈8 genuinely ambiguous ones (`PSJAO401` `GSJA401B` `[1660,3]`,
ﾁｪｯｸ `[20,14]`/`[224,14]`, `GSJA401F` `[21,14]`/`[118,14]`; `PSJAO241` `GSJA241A` `[8,3]`, ﾁｪｯｸ `[64,14]`; `PSJAO704`
`GSJA704B` `[395,4]`) are 要確認 only when both operators share one line outside brackets with three or more
operands and the または does not join two values of the same item — report such a line only when you are reading
that cell anyway.

### W11 — 明細項目の「(1-N)」 (my-review-skills チェック観点 〔課題1580〕〔回答 20261002 No.97〕, call-out 画面設計書 列24/行348 「明細項目で取得数が可変の項目の場合、項目名には「項目(1-N)」の記載を行う。」; adopted 2026-11-11)

Ⅴ only, parsed as W1 parses it (areas, header labels, Ⅴ ends at `Ⅵ．`); hidden rows with 【非表示】. Match the marker
after NFKC: `(1-N)`, and as the same marker `(0-N)`, `(1-M)`/`(0-M)` (a second level of repetition — `PXJCO192`
`GXJC192D` `[171]` `処置指示No(1-M)`). Both rules are 低.

**W11a — 表示 に (1-N).** The marker belongs on 画面項目名; 表示 is the caption shown. Flag a 表示 that carries it:
`PSJAO401` `GSJA401F` `[782]`/`[879]` 工程ﾍｯﾀﾞｰ(1-N) / 表示 `工程(1-N)`, `PSJCO302` `GSJC302A` `[653]` 工程ﾍｯﾀﾞｰ / 表示
`工程(1-N)` (its 画面項目名 lacks the marker as well — say both in one line). These three are the corpus (2026-11-11).
A 表示 of `-` means "show the 画面項目名" and is never a finding (回答 20261023 PSJCO304 No.123) — do not ask to copy
`(1-N)` into it.

**W11b — 取得数が可変の明細の項目に (1-N) がない.** In an area of repeating rows whose count comes from the data (a
list: rows numbered by a `No` item, ticked by a per-row `選択`, drawn as a list in Ⅰ, fed by a Ⅲ block that returns
several rows), every per-row item is named `項目(1-N)`. Rows the user adds (行追加/追加ﾎﾞﾀﾝ) are a variable count
too. Per-row items include `No` and `選択` — in the lists that use the marker, `No(1-N)` outnumbers `No` 32 to 12
and `選択(1-N)` `選択` 25 to 11 — controls drawn in each row (a row's 詳細ﾎﾞﾀﾝ/ﾘﾝｸ/RadioButton, `PSJAO401`
`GSJA401B` `詳細ﾎﾞﾀﾝ(1-N)`), and Hidden items that hold a value of each row's record (its 排他ﾌﾗｸﾞ, keys — the 説明
or 初期値 names a per-row source, or a sibling screen names the same item with the marker: `GSJA401F` `[823]`
`排他ﾌﾗｸﾞ(加工手順構成)(1-N)` beside `GSJA401B` `[1208]` without). A Hidden item holding one value for the whole area
is not per row; when you cannot tell, leave it out. Never flagged: items that are not per row — buttons above or
below the list (行追加/行削除/Excel取込…), the header select-all (`選択(ﾍｯﾀﾞｰ)`, `全選択` `PSJAO203` `GSJA203A`
`[469]`), heading and legend Labels (`通常工程`, `振向元⏎(ﾍｯﾀﾞ1段目)`, `入炉対象一覧`, `■橙：変更箇所`), one-value
items of the area (合計, 件数, an area-wide RadioButton/ComboBox). Not variable, so not this rule: repeats of a fixed
count named by their own numbers (`不良数①～⑤`, `(直行1)`…`(直行4)`, `1～15`), a totals area (`PXJCO131`
`GXJC131A` G2)明細合計領域 `[1967]`), an area showing one record (`PXJCO122` `GXJC122A` G3)明細表示領域; also a list
area whose Ⅲ block takes only the first record, `※ 先頭ﾚｺｰﾄﾞのみ取得`, whatever its 取得件数 says).
- **Where the marker goes**: last, after the item's own brackets and before `※n` — `No(変更前)(1-N)`, `処置指示No(1-M)⏎※2`.
  One marker is enough for an item repeated two ways (rows × columns, `工程ｺｰﾄﾞ(1-N)` in `GSJA401F`'s 層No × 工程
  grid), and `(1-N)×(1-M)` is fine; a column repeated across (`工程ﾍｯﾀﾞｰ(1-N)`) takes the marker like a row.
- **Mixed area** — some per-row items carry the marker, some don't: name the ones without. `PSJCO207` `GSJC207A`
  G2)明細領域 `[233]` `No` (its other 18 items carry it); `PSJCO503` `GSJC503A` G3)受入明細領域 `[530]` 選択 / `[531]` No.
- **Whole area without it**: one entry for the area, not its items — `PSJAO203` `GSJA203A` G2)明細領域 (header row
  `[468]`).

Measured 2026-11-11 over the visible 画面設計書 sheets of the 122 books: of the Ⅴ areas that look like lists (title
明細/一覧/履歴/ﾘｽﾄ, or a `No`/`選択` item), 17 mark every item, 77 are mixed (mostly buttons and headings — not
findings), and 176 carry no marker at all — an upper bound, since that heuristic also catches fixed and one-record
areas. The rule is stated, the practice is uneven: **one line per sheet**, listing its areas (whole area / named
items), so it does not bury the rest of the report.

### W12 — 大項目の間の空行 (call-out 画面設計書 列12/行44 「大項目の間は２行とする。小項目は１行でよい。(石)」; my-review-skills 〔項目5〕〔機械〕; 回答 20261002 No.52・53, 20261023 PSJCO304 No.41; adopted 2026-12-07)

A major heading is a col-2 (B) cell whose live text starts with a Roman numeral and `．`/`.` (`Ⅰ．`…`Ⅻ．`). Every
major heading except the sheet's first has exactly **two** blank rows above it. One blank row is enough when the
row above it is covered by a shape or picture (I/O関連図, 画面ﾚｲｱｳﾄ: the picture often reaches into the next row,
回答 No.53). Three or more is NG. Zero rows under a shape is 要確認: check where the picture really ends. Severity
低, **one line per sheet** listing each heading with the count found (`[61,2] 1行`, `[39,2] 11行`).

Run the scan instead of counting by eye. Two blank rows look like one at most zoom levels.
`python _shared/scripts/marking_scan.py <workbook.xlsx> <scratch>/marking.txt [--hidden] [--tsv]`
(about 1 s per book; 3.7 s at the 90th percentile; 30-70 s for `SXJCB141`). It writes one line per candidate:
`W12 <sheet> [r,2] <verdict> 直前の行n=<セル|結合|罫線|図形> <heading>`. It also prints W13 and W14 candidates.
Read each line in the workbook or the dump before reporting it.

- **Blank row.** No value in cols 1-104 (A-CZ). Struck text is a value: the row is still there, so a struck block
  followed by two blank rows is fine. The row is also not blank when a shape or picture that ends above the heading
  covers it (rows beside a shape that crosses the heading row — a picture on the 3D half, a big I/O関連図 frame — are
  judged by their cells only: `PSJCO502` `GSJC502B` `[1087,2]`, where the Tab遷移ｲﾒｰｼﾞ on the 3D half covers rows
  1085-1086 and the 2D half shows two blank rows, is fine), when it is
  spanned by a merged cell whose anchor holds text, or when it is a table row (≥ 10 cells with a left, right or
  bottom border). The row just under a table that has only top borders counts as blank, because it looks blank.
  Revision-margin text (col ≥ 105) never makes a row non-blank.
- **Hidden rows** are skipped in the count: they are neither blank nor content. The verdict says `・非表示行n`.
- **Shapes.** A shape closes the section only when it ends above the heading. A shape that crosses the heading row
  does not, for example a big I/O関連図 frame or a picture on the 3D half beside the text. The script marks it
  `・図形が見出しにかかる`: read those lines.
- **Sub-levels.** A numeral that does not go up starts a sub-level, not a major heading (帳票設計書 Ⅲ．編集仕様 >
  「 Ⅰ．1ﾍﾟｰｼﾞ目」).
- **Not findings:**
  - the sheets 詳細設計*, *画面ｲﾒｰｼﾞ*, *参考* and 更新条件表記載例;
  - the 機能定義書 Ⅳ col-3 screen headings (「A.…」「B.…」), which are not major (回答 20261023 PSJCO304 No.41);
  - the sheet's first heading;
  - gaps between sub-items: 小項目 1行 is not judged mechanically. The ﾌｧｲﾙ出力仕様書 rule of one row between
    「1.ﾍｯﾀﾞｰ」「2.明細」「3.ﾌｯﾀｰ」 〔課題165-224〕 is not scanned.

Measured 2026-12-07 over the 129 工程管理 PHASE1-3 books: 1,666 sheets including hidden non-leftover sheets, and
2,515 headings judged. 2,163 are OK. The other 352 are candidates in 95 books and 250 sheets:

| Gap found | Candidates |
|---|---|
| 1 row | 250 |
| 3 or more rows | 68 (3行 40, 4行 20, 5行 4, 6行 1, 7行 1, 11行 2) |
| 0 rows under a shape | 32 |
| 0 rows | 2 |

By sheet: 画面設計書 139, 機能定義書 110, ﾁｪｯｸ処理設計書 41, ﾌｧｲﾙ出力仕様書 32, ﾌｧｲﾙ入力仕様書 16, 帳票設計書 9.
Every 1-row and 3+-row candidate sampled was real.

Examples:
- `PSJCB301` ﾁｪｯｸ処理設計書 `[61,2]` Ⅱ．ﾁｪｯｸ処理詳細: only row 60 is blank.
- `PSJCO602` 機能定義書 `[12,2]` Ⅱ．I/O関連図: only row 11 is blank.
- `PSJAO702` `GSJA702A` `[39,2]` Ⅱ: 11 blank rows under the layout picture, which ends on row 27.
- `PSJCOC01` 機能定義書 `[34,2]` Ⅲ: 11 rows.
- `PSJAO202` `GXJA202A` `[85,2]` Ⅳ: 4 rows.
- 要確認: `PSJCO404` `GSJC404A` `[56,2]`, where the picture ends on row 55.

### W13 — 取り消し線の行に変更履歴がない (my-review-skills 〔機械〕〔課題165-180〕「取り消し線の行に変更履歴なし」; adopted 2026-12-07)

Change-marking hygiene, **低**. A block of consecutive rows with struck text in cols 1-104 needs a change memo on at
least one of its rows:
- A struck merged cell spans all of its rows.
- Rows with nothing in the body do not break a block.
- A change memo is any text at col ≥ 105 (DA onward), or a dated memo cell 「yyyy/m/d <担当> …」 anywhere on the row.
  (No dated memo sat in CV-CZ, cols 100-104, on 2026-12-07, so W2's col ≥ 100 margin gives the same result.)
  Some sheets keep memos in a body column such as 画面設計書 col 59. That misplacement is the call-out
  「履歴は欄外に記載する。(2D/3Dに記載しないこと)」, not W13.

Only a total absence of memos is a finding. The memo's wording, date and author, and which change it names, are
left to the author (回答 20261002 No.48・50・73〜76・102). Write **one line per sheet** listing the blocks, for
example `行125-126 行削除 [125,4]…` or `行88 語の削除・変更 [88,3]`. The scan above prints them as W13 lines.

- **Neighbouring memo.** A memo on the row directly above or below covers the block only when it is visibly the
  same edit: the memo row carries the other half of it, as coloured or struck text continuing the same sentence or
  merged cell. Otherwise report the block. The script shows the neighbour as `・隣接行nに履歴`. In 更新条件表 the
  update table (cols 2-51) and the 取得条件 panel (cols 54-104) share rows but shift independently, so a
  neighbouring memo there is usually another change's.
- **The same edit's memo elsewhere.** A moved row (struck at the old place, red at the new place, memo only at the
  new place) or a struck reference whose memo sits on the block it refers to is still reported, but cite that memo
  in the fix: 「`[13,105]` にも `[10,105]` と同じ履歴を」 (`PSJCO502` `ﾁｪｯｸ処理設計書(GSJC502C)` row 13 → row 10;
  `PSJCO306` `更新条件表(TXJCM008)` `[9,16]` vs the memos at `[24,105]`-`[36,105]`, NCRN-9775). Expect 「記載済み」
  answers there.
- **Merged cells.** A memo on any row the merge spans counts. `PSJCB301` `TSJCV016` `P9:AY11` has its memo at
  `[9,105]`/`[10,105]`, so it is memoed. my-review-skills reports P9 there: that is its false positive.
- **Not findings:**
  - a sheet with struck text but no dated memo at all. This is 流用新規 (create-design-doc marks the diff from the
    copy source with strike and colour, with no row memos by design), or an author who keeps the history on 表紙
    only. There are 18 such sheets; `PSJCO405` alone would otherwise give 103 lines;
  - 表紙 and 改訂履歴 sheets;
  - memo sheets (補足, QA…, 比較, step…, 帳票ｲﾒｰｼﾞ…);
  - hidden leftover sheets (design-doc-internal-consistency's one line);
  - a deleted row whose cells are only partly struck. The row is grayed (回答 20261006 No.48). W13 asks whether a
    memo exists, not whether the strike is complete;
  - the order of old and new text. 見え消し is being replaced by plain deletion (回答 20261023 PSJCO304 No.42).
- **In a follow-up**, `rev-followup-check` does not list W13. Its Step 6 already drops a fix without a margin
  memo.

Measured 2026-12-07 (129 books): 8,499 struck blocks, of which 8,183 have a memo on a row of the block. The other
316 are candidates in 50 books and 154 sheets: 266 are 語の削除・変更 and 50 are 行削除. 107 of them have a memo on
the neighbouring row. Two books give most of the candidates:
- `PXJCO152`: 48.
- `PSJAO501`: 41, mostly an unrecorded 設備→資源GRP rename across GSJA501B/C. Its 表紙 `[96,25]` records the rename
  for GSJA501E only.

Examples:
- `PXJCO152` 機能定義書 `[88,3]` `A-[-⑤-]④.実行処理`: ④ is red, and rows 87-89 have no memo.
- `PXJCO101` `GXJC101A` `[109,6]`/`[109,17]` `製造ｵｰﾀﾞｰ[-投入-]発行数`.
- `PSJAO501` `GSJA501B` `[513,12]` `起動時(新規[-,ｺﾋﾟｰ-])`.
- `PSJCB301` 機能定義書 rows 125-126: the struck No. `1` row has no memo.
- `PSJCB301` 機能定義書 `[35,27]`: memos only on rows 34 and 36. Read them before reporting.

### W14 — 変更した文字が作者の色になっていない (my-review-skills 〔課題165-178・189・190・191〕「追加・変更した文字は赤字」; adopted 2026-12-07)

Change-marking hygiene, **低**. Text that was added or changed is written in the author's change colour. Red
`FF0000` is the house colour, but some authors use blue or green consistently (`0000FF`, `3333FF`, `0070C0`,
`00B050`). Learn the convention from the other changed rows with the same memo date in the workbook, and never
assume red. Write one line per sheet. The scan prints W14 lines with the date's ratio, for example
`2026/11/13 の色付き 270/271行`.

- **replace-black — 確定.** A struck token is directly followed by black live text of the same shape: `[-D-]C`,
  `[-②-]①`, `[-40-]150`, `[-LEFT-]INNER`. The new token was typed in black. A struck prefix of a longer word
  (`[-S-]XJZ7013`) is a deletion, not a replacement.
- **row-black — 要確認.** The row's memo says 変更/追加/修正/訂正/記載, but the row has no colour and no strike.
  The script keeps such a row only when, within ±5 rows, other rows with the same memo date are coloured in the same
  columns. The black text may be the change, or the memo may describe something not visible (a format change, a
  moved row).
  - Without the previous revision, the verdict stays 要確認.
  - With the previous revision, it is 確定: run `xlsx_diff.py` against the baseline, as rev-followup-check does,
    and a changed cell whose new live text is black is the finding.
- **Gate.** The script reports a date only when its coloured rows are at least 60 % (and at least 2) of that date's
  replace-black, row-black and coloured rows. It skips a sheet where that date's own rows are mostly black (3 or
  more rows, under 50 % coloured): the author's convention there is black.
- **Not findings:**
  - a numbered table row. The script drops every row whose first live cell is a number, since every author retypes
    Nos in black; a black edit elsewhere on such a row (`PSJCO306` `TSJCD107` row 303) is found only by `xlsx_diff.py`
    against the baseline;
  - table header rows;
  - a row-black row within ±2 rows of a change that has no memo. The memo belongs to that change and is misplaced;
  - revert memos (取消, 戻し);
  - memos that only say 削除.
- **Probable false positive, read the whole value:** a deletion inside a token leaves black text that was already
  there, for example `PSJCO307` `TXJCM006` `[170,74]` `"[-0-]00016"`.
- **In a follow-up**, `rev-followup-check` does not list W14. Its Step 6 already drops a fix without red text.

Measured 2026-12-07 (129 books). The dated memo rows break down as:

| Kind of memo row | Rows |
|---|---|
| coloured | 66,246 |
| row-black, before the sibling and renumbering filters | 8,266 |
| replace-black, before the date gate | 176 |
| struck only (a deletion) | 14,300 |

54 candidates remain, in 20 books and 31 sheets: 13 replace-black and 41 row-black.

Examples:
- `PSJCB301` 機能定義書 `[115,12]` `[-D-]C`: memo 2026/11/13, and 270 of the 271 rows changed that day are coloured.
- `PSJCB301` `TSJCV016` `[9,16]` `[-①画面(GSJC301A)、②-]①起動ﾊﾟﾗﾒｰﾀ` (2026/10/1).
- `PSJCO204` `GSJC204A` `[627,20]` `①[-G6-]G7).`
- `PSJCO307` ﾁｪｯｸ処理設計書(GSJC307B) `[11,59]` `(1[-3-]0)` and `[48,59]` `([-12-]9)`.
- row-black: `PSJCB301` 入力体系による取込ﾁｪｯｸ `[13,5]`-`[13,10]` and `[18,5]`-`[18,10]` `×` (2026/11/25; 7 of the
  9 rows that day are coloured).
- row-black: `PXJCO124` 機能定義書 `[202,4]`/`[277,4]`/`[306,4]` (2026/5/15 追加).

**Rounds.** The scan lists every round (`PXJAO701` gives 7 lines from 2024/1/16). In a full REV report, list only
the candidates whose memo date is after the program's previous REV (the last REV list's A2 date, or the newest memo
date when no list is at hand), and sum up older rounds in one line 「過去の改訂(～yyyy/m/d)にも黒字の変更 n 件」.
W13 blocks have no memo date: list them all.

### W15 — 画面ｸﾘｱﾎﾞﾀﾝにﾒｯｾｰｼﾞを出さない (call-out 画面設計書(GXJA802A) 列44/行287 「画面ｸﾘｱﾎﾞﾀﾝ押下時のﾒｯｾｰｼﾞは不要(ｺﾍﾞﾙｺKK)」; adopted 2026-12-07)

画面設計書 Ⅳ: the 画面ｸﾘｱﾎﾞﾀﾝ event — the one whose 画面項目 (col 5) reads 画面ｸﾘｱﾎﾞﾀﾝ once spaces and line breaks
are removed (`PSJCO502` `GSJC502B` `[876,5]` 「画面ｸﾘｱ⏎ﾎﾞﾀﾝ」) — has `-` in its ﾒｯｾｰｼﾞ column (col 43), and its 処理内容
shows no confirmation. A
confirmation message there is **低**, one line per sheet listing the events. Examples of such messages:
`ｸﾘｱします。よろしいですか？`, `設定をｸﾘｱします。よろしいですか？`, with or without a message ID
(`PXJCO313` `XJZ7004`). The fix is `-` in the ﾒｯｾｰｼﾞ column.

The rule is being applied: after REV, `PSJCO301` `GSJC301A` `[38,43]`, `PSJCO304` `GSJC304A` `[293,43]` and
`GSJC304B` `[230,43]` struck exactly this message.

- **Not findings:**
  - other clear buttons (明細ｸﾘｱ, 分割設定のｸﾘｱ…) and mode switches that clear the screen. The call-out is about
    the 画面ｸﾘｱﾎﾞﾀﾝ only;
  - a message that is already struck;
  - what 画面ｸﾘｱ resets. That is the 検索条件保存ﾏｽﾀ wording of 〔観点33〕, not this rule.

Measured 2026-12-07 over the 画面設計書 Ⅳ of the 129 books: 176 画面ｸﾘｱﾎﾞﾀﾝ events in 95 books. 146 have no
message. 30 have one, in 19 books and 30 sheets:
- PH1/PH2: `PSJAO203` GSJA203B `[977]`; `PSJAO241` GSJA241B, all three tabs; `PSJAO401` GSJA401B `[881]` and
  GSJA401F `[558]`; `PSJAO702` GSJA702A `[146]`; `PXJAO233` GXJA233B `[388]` and GXJA233C `[108]`; `PXJCO906`
  GXJC906A `[436]` and GXJC906B `[650]`; `PXJCO313` GXJC313A `[548]`.
- PH3: `PSJAO205` GSJA205B/D; `PSJCO402` GSJC402A `[377]` and GSJC402B `[170]`; `PSJCO801` GSJC801B; `PSJCO802`
  GSJC802B/C; `PSJCO806` GSJC806A; `PSJCOA06` GSJCA06B; `PSJCOA09` GSJCA09B/D/F; `PSJCOB02` GSJCB02A; `PSJCOB06`
  GSJCB06A; `PSJCOB07` GSJCB07A; `PSJCOB09` GSJCB09B; `PSJCOB10` GSJCB10B/C.

The PH3 events copy one template. Expect the message in new docs.

### W16 — ｽﾞｰﾑ後のﾌｫｰｶｽ (call-out 画面設計書(GXJA802A) 列6/行299 「ｽﾞｰﾑﾎﾞﾀﾝ押下時の処理完了後ﾌｫｰｶｽ移動は行わない。ただし、個別に設定する必要がある場合は移動可能とする。(ｺﾍﾞﾙｺKK)」, with 列42/行279 「ｲﾍﾞﾝﾄ後のﾌｫｰｶｽ移動の記載を行う。ﾛｽﾄﾌｫｰｶｽ時は不要(宮)」; adopted 2026-12-07)

画面設計書 Ⅳ. The rule covers two kinds of event:
- every zoom button (画面項目 `…ｽﾞｰﾑ`);
- a button or link whose only job is to open a zoom and take its value (`管理No検索ﾎﾞﾀﾝ`, `移動ﾛｯﾄ検索ﾎﾞﾀﾝ`).

Its last step is the house sentence 「処理完了後、ﾌｫｰｶｽ移動は行わない。」. 「ﾌｫｰｶｽは移動しない。」 and 「ﾌｫｰｶｽは<ｽﾞｰﾑ>のままとする。」
mean the same and are fine.

- **Focus moved after the zoom — 低, 要確認.** For example 「ﾌｫｰｶｽを次TAB位置にｾｯﾄする。」 or 「G1.作業者ｺｰﾄﾞにﾌｫｰｶｽする。」.
  The call-out allows a move when the screen needs one, so ask rather than order: 「ｽﾞｰﾑ後のﾌｫｰｶｽ移動は原則行わない
  (ｾﾙﾌﾁｪｯｸ 列6/行299)。個別に必要な場合はその旨を、不要なら『処理完了後、ﾌｫｰｶｽ移動は行わない。』に」. Write one line
  per sheet listing the events.
- **No focus sentence — 低.** Add 「処理完了後、ﾌｫｰｶｽ移動は行わない。」.
- **Not this rule:**
  - a button that runs the zoom's result through a check and adds rows (`PSJCO501` GSJC501B `[792]` and `PSJCO502`
    GSJC502B `[875]` 管理No選択ﾎﾞﾀﾝ). Their focus is that screen's design;
  - a button that opens another program's sub-screen, even one that returns a value (`PSJCO502` `GSJC502B` `[929]`
    編集ﾎﾞﾀﾝ → PSJCO510): it is not a zoom;
  - the ﾛｽﾄﾌｫｰｶｽ of the code item, which needs no focus sentence (call-out 列42/行279);
  - ｽﾞｰﾑｲﾝ/ｽﾞｰﾑｱｳﾄ of a picture;
  - the other focus call-out, 列59/行284 「検索ﾎﾞﾀﾝのｲﾍﾞﾝﾄがある場合、「ﾌｫｰｶｽを検索ﾎﾞﾀﾝにｾｯﾄする。」にする」.

Measured 2026-12-07 over the 129 books: 613 zoom events, which are 601 buttons named ｽﾞｰﾑ and 12 zoom-only buttons
or links.

| Focus after the zoom | Events | Books | Sheets |
|---|---|---|---|
| stays (473 use the house sentence) | 543 | 76 | |
| moves | 60 | 12 | 16 |
| no focus sentence | 8 | 5 | |

Events that move the focus:
- `PXJCO128` GXJC128B `[465]`-`[482]`: 10.
- `PXJCO163` GXJC163B `[735]`-`[753]`, `[909]`, `[911]`: 10.
- `PXJCO134` GXJC134A `[431]`-`[444]`: 9.
- `PXJCO124` GXJC124A `[829]`-`[885]`: 6.
- `PXJCO313` GXJC313A `[550]`-`[555]`: 6, each 「ﾌｫｰｶｽを次TAB位置にｾｯﾄする。」.
- `PSJAO502` GSJA502A/B/C: 6, 「ﾌｫｰｶｽはG1.<ｺｰﾄﾞ>に移動する。」.
- `PXJCO906` GXJC906A/B: 5.
- `PXJCO123` GXJC123A `[509]`/`[513]`.
- `PSJCO205` GSJC205A `[392]`/`[393]`.
- `PXJCO122` GXJC122A `[634]`.
- zoom-only buttons: `PXJCO130` GXJC130A `[209]` and GXJC130B `[670]`; `PSJCO902` GSJC902B `[148]`.

Events with no focus sentence:
- `PXJAO701` GXJA701B `[1292]`.
- `PXJAO233` GXJA233A `[394]` and GXJA233B `[468]`.
- `PSJCO205` GSJC205A `[400]`.
- `PSJCO305` GSJC305A `[422]`/`[423]`.
- `PXJCO101` GXJC101A `[586]`/`[587]` (links).

The movers write a deliberate per-item tab chain, so expect 「個別に必要」 answers and keep the 要確認 wording.

### W17 — 非活性項目の名称は黒文字 (call-out 画面設計書(GXJA802A) 列33/行8 「画面項目非活性時、名称が表示される箇所は灰色文字でなく、黒文字。」, also レビュー観点 row 18; adopted 2026-12-07)

In the Ⅰ．画面ﾚｲｱｳﾄ picture, disabled items keep black text, and so does a name shown beside a code (`取引先略式名`,
`作業者名`). The house way to show "not editable" is a gray background, as in the sample GXJA802A
取引先略式名/取引先名. Gray text in such a field is **低**, one line per sheet naming the fields.

A text-only REV cannot see this. Check it while reading the Ⅰ picture: design-doc-internal-consistency check 5
extracts it with `_shared/scripts/extract_images.py <workbook> <scratch>/img --sheets ^画面設計書`. When no picture is
read, put W17 under "not checked".

- **Not findings:** gray (disabled) buttons, including a Button drawn as gray text without a frame (`PSJCO306`
  `GSJC306A` 実績表項目, Ⅴ `[735,18]` = Button); unselected tab captions; anything on 画面ｲﾒｰｼﾞ sheets (not reviewed) or on a sheet whose name contains 参考 (out of scope).

Measured 2026-12-07:
- Text: no design cell in the 129 books pairs 非活性 with a colour word or says 灰色文字.
- 画面設計書: 219 of the 220 visible sheets draw Ⅰ as a picture. None of the 10,061 cells above Ⅱ has gray text.
- 画面ｲﾒｰｼﾞ sheets: 74 gray cells, all of them `PSJAO241`'s unselected tabs.
- Pictures: five were sampled, and all draw disabled and name fields black on gray: `PXJCO128` GXJC128B, `PSJCO305`
  GSJC305A, `PXJCO163` GXJC163B, `PSJCOB10` GSJCB10B, `PSJAO401` GSJA401A.

Expect few findings. The rule is here so that a new mockup does not regress.

Validation of W12-W17, 2026-12-07, on two books not used above (`PSJCO306`, `PSJCO502`): the scan ran in 1.6-1.9 s and
gave W12 2 (both 1-row gaps, `GSJC306A` `[63,2]`, `GSJC306B` `[25,2]`) and W13 5, all real; an independent re-count
matched it exactly. W14-W17 gave none (3 画面ｸﾘｱ events, 12 zoom events, 3 pictures read). The wording fixes above
(shapes beside a heading, memos of the same edit elsewhere, numbered rows, line breaks in item names, sub-screen
buttons, frameless gray buttons) come from that run.

### W18 — ｱｺｰﾃﾞｨｵﾝ見出しの TAB 順 (05.ｼｽﾃﾑ共通設計書 工程管理共通ﾙｰﾙ 21)「ｱｺｰﾃﾞｨｵﾝのﾀﾌﾞ操作について」, rewritten 2026/12/9 by 藤崎, 改訂履歴 No.119; ｾﾙﾌﾁｪｯｸ用 レビュー観点 No.39 and its sample GXJA802A `[336,21]` 検索条件 = 15; adopted 2026-12-11)

The rule (`01_Doc\04_共通設計\05.ｼｽﾃﾑ共通設計書.xlsx`, sheet `工程管理共通ﾙｰﾙ` `[1446]`-`[1506]`, two pictures there): keep
the screen's Z order (row by row, left to right) or N order (column by column, top to bottom), and put every accordion
heading into the TAB order.
1. **The 「検索条件」 accordion at the top of a list screen** (example GXJC101A): the heading goes last, after the list's
   表示件数 and ﾍﾟｰｼﾞ送り. The search items keep their numbers, so the screen opens on the first search item.
2. **Every other accordion** (between items; example GXJC129B): number top-down, the heading right before the items
   inside it — 更新理由 → heading 明細 → 明細 items → heading 詳細項目 → its items.

Read 画面設計書 Ⅴ: the rows whose 属性 is `Accordion` (no other spelling occurs; names with `ﾍｯﾀﾞｰ` are table headers
and 選択(ﾍｯﾀﾞｰ)), and the TAB column by its label, as in W1. A TAB may carry a footnote (`32⏎※5`): read the leading
number. Run `_shared/scripts/accordion_tab_scan.py <workbook.xlsx>` (zip only, about 1 s a book): one line per heading
with the sheet's largest TAB, top/mid/● and a verdict below. Then confirm each non-OK line against the Ⅰ picture
before writing it up: use the PNGs extracted for design-doc-internal-consistency check 5, or, when W18 runs without
it, run `_shared/scripts/extract_images.py <workbook> <scratch>/img --sheets ^画面設計書` yourself.

Terms the script and this section use:
- **inside**: the item rows after the heading in the same Ⅴ area, up to the next `Accordion` row or area title. An area
  title is a col-3 line that starts `共通` or `G<n>)` (`G 1)` too). A `No.` header line or a `※`/continuation line is not
  an area change: GXJC129B `[614]` `No.` sits between G2's title and its heading. In the picture an accordion can
  hold more than one Ⅴ area (PSJCO405 GSJC405A ▼予定との比較 holds G3 依頼先 and G4 依頼元); the check only needs the
  first inside item, so cutting at the area title is enough.
- **at the top**: no item outside the `共通` area above the heading in Ⅴ carries a TAB number. The 共通 buttons are
  listed first in Ⅴ but sit in the button bar, so they never make a heading "not at the top", wherever their numbers fall
  (after the inputs in most books, between G2 and G3 in GXJC906B). GXJC129A `[607]` 検索条件 is not at the top: G1 管理者ｺｰﾄﾞ `[601]`
  (TAB 1) is above it, and its heading is 2.
- **●-style sheet**: some PH3 books mark TAB stops `●` instead of numbering them (the first item `1`, the rest `●`):
  PSJAO202/203/205, PSJCO801/802/805/806/807, PSJCOA06/A09, PSJCOB01/B06/B09/B10. The heading takes `●` there, as
  藤崎 did in PSJAO203 GSJA203A/B (2026/12/10, NCRN-11545). "Last" cannot be written with `●` and is not checked.

Findings, **中** unless marked, one line per heading — when a heading hits two of them (W18c and W18d together), name
both in that one line:
- **W18a — the heading has no TAB.** `-`, blank, or anything but a number on a numbered sheet. Give the number in the fix:
  - rule 1: the sheet's largest TAB + 1 (「21) 1. により TAB 順の最後 → 43」);
  - rule 2: right after the numbered item above it, so its first inside item follows, and every later number moves up
    one (「21) 2. 上の 単価(33) の次 → 34、中の 予定日 以降 +1」);
  - a ●-style sheet: `●`.

  When one sheet has both kinds unnumbered, put the rule-2 headings in first and give the rule-1 heading the largest
  number after those moves: PSJCO405 GSJC405A 予定との比較 `[2094]` → 47 (later items +1, largest 50 → 51), then 検索条件
  `[1928]` → 52, not 51, which would collide with the moved ｶﾚﾝﾀﾞｰ(依頼元予定日). The script already counts this.
  **要確認** when the two halves of rule 2 cannot both hold: PSJCO204 GSJC204A `[727]` 検索条件 has G1 作業者ｺｰﾄﾞ (TAB 41,
  the largest) above it, and its first item 検索区分 is TAB 1. Ask whether 1. or 2. applies.
- **W18b — a 検索条件 heading at the top that is not last.** Another Ⅴ item on the sheet has a TAB ≥ the heading's.
- **W18c — a heading in the middle, out of place.** Numbered, not at the top, and one of:
  - (i) an inside item has a smaller TAB than the heading;
  - (ii) an item outside the accordion takes a TAB between the heading and its first inside item;
  - (iii) the item holding the next lower TAB is below the heading in Ⅴ (not above it, and not a 共通 button).
  Judge only the heading's neighbours. Whole screens are not top-down:
  - GXJC161B starts at G4 実績情報 (TAB 1). Then G1 途中入力ﾘﾝｸ is 94, heading 詳細 95, G2 積層入力ﾎﾞﾀﾝ 96, heading
    次工程情報 97, and its items 98-101.
  - GXJC906B numbers G1-G2 (1-10), the 共通 buttons (11-18), then G3's heading (19).
  Both are right.
- **W18d — a duplicate number.** Another Ⅴ item on the sheet has the heading's TAB: the heading was put in and the later
  numbers were not moved.

  For W18b-W18d, give the number the same way as W18a: rule 1 → after the largest; rule 2 → right after the numbered item
  above. If that number is unused (a gap), move nothing else; otherwise the later numbers move up one. Example: a 明細
  heading numbered 6 under 更新理由 (3), with 作業開始日 at 5 and 6 also used by ｶﾚﾝﾀﾞｰ(作業開始日) → 4, which is free.
- **W18e — an accordion with no Ⅴ row.** Ⅳ opens and closes one (「…ｱｺｰﾃﾞｨｵﾝ閉開を行う。」), or the Ⅰ picture draws one
  (a ▼/▲ heading bar), but Ⅴ has no `Accordion` row, so the heading has nowhere to carry its TAB. PSJAO205 GSJA205C:
  Ⅳ 共通 `[90]` No.1 「表示/非表示切替領域」 ｸﾘｯｸ時 「検索条件欄のｱｺｰﾃﾞｨｵﾝ閉開を行う。」, and Ⅴ G1 starts at 品目ｺｰﾄﾞ
  `[121]`. The fix adds the row (属性 Accordion, TAB as above). A detail screen's 「遷移前の検索条件(ｱｺｰﾃﾞｨｵﾝの開閉状態も
  含む)を復元」 is about the list screen, not this.
- **要確認, not a finding:**
  - A 検索条件 heading that is not at the top but is numbered last: PSJAO701 GSJA701A `[442]` = 31, the largest. G1
    ﾕｰｻﾞｰ設定領域 (対象ﾃｰﾌﾞﾙ … 出力形式, TAB 1-6) is above it in Ⅰ and Ⅴ, while GXJC129A, the same shape, was numbered
    top-down. Ask: 「上に入力項目があるので 21) 2. なら 7（出力形式の次）。1. として最後にするなら GXJC129A(2) とそろえる」.
  - A top heading that is not 検索条件 (or not on a list screen) and is not last. Rule 1's text names the list screen's
    検索条件, but the rule's author numbered PSJAO501 GSJA501C `[309]` 基本情報 (19) and GSJA501E `[781]` (57) last, so
    the first input keeps the opening focus. Last is not a finding. First (or `-`) is 要確認, naming both readings.
- **Not findings:**
  - gaps in the numbers (the sample skips 10 and 13);
  - where the 共通 button bar falls in the TAB order;
  - an accordion whose inside items are all Label/Hidden (PXJCO130 GXJC130B, four headings 9/10/11/14). The heading
    still needs its number (W18a); its body does not;
  - the heading's Ⅳ event (ｸﾘｯｸ時 閉開) and its 画面項目ID (`XJZ0283` in the sample), which other checks own.

Measured 2026-12-11 (SVN r86018) over the 130 PHASE1-3 books: 92 `Accordion` rows on 81 sheets in 64 books.
- **Fixed by 藤崎 on 12/9-12/10** (NCRN-11162〜11179, 11537〜11551; memo 「ｱｺｰﾃﾞｨｵﾝ見出しにTAB順を振る（工程管理共通ﾙｰﾙ
  21)）」): 49 headings, all OK except GSJA701A (要確認 above).
  - 29 top 検索条件 headings and 2 top 基本情報 headings (GSJA501C/E): all last.
  - 15 middle headings, all passing W18c: PXJCO129 GXJC129A ×1 and GXJC129B ×2, PXJCO130 GXJC130B ×4, PXJCO161
    GXJC161B ×2, PXJCO163 GXJC163B ×2, PXJCO906 GXJC906A ×1 and GXJC906B ×3.
  - GSJA203A/B: `●`.
- **Still `-`: 43 headings in 31 books** (W18a; GSJC204A is 要確認). Rule 1, top 検索条件:
  - PSJCO208 GSJC208A `[402]` (→42), PSJCO304 GSJC304A `[355]` (→43), PSJCO311 GSJC311A `[574]` (→32);
  - PSJCO402 GSJC402A `[427]` (→27), PSJCO403 GSJC403A `[1912]` (→51), PSJCO404 GSJC404A `[1697]` (→24),
    PSJCO405 GSJC405A `[1928]` (→52) — each after its sheet's middle heading below;
  - PSJCO604 GSJC604A/B/C `[282]`/`[470]`/`[231]`;
  - PSJCOA01 GSJCA01A `[222]`, PSJCOA03 GSJCA03A `[350]`, PSJCOA10 GSJCA10A `[197]`;
  - PXJCO128 GXJC128A `[475]`, PXJCO134 GXJC134A `[503]`, PXJCO165 GXJC165A `[563]`, PXJCO193 GXJC193A `[759]`,
    PXJCO313 GXJC313A `[616]`.

  Rule 2, in the middle:
  - PSJCO306 GSJC306A `[684]` 直近作業実績 (→10, body all Label);
  - PSJCO403 GSJC403A `[2036]` 予定との比較 (→34);
  - PSJCO404 GSJC404A `[1748]` 取込指定 (→23);
  - PSJCO405 GSJC405A `[2094]` 予定との比較 (→47);
  - plus PSJCO204 GSJC204A `[727]` (要確認 above).

  ●-style, 20 headings: PSJAO202 GXJA202A, PSJAO205 GSJA205A, PSJCO801 GSJC801A/C, PSJCO802 GSJC802A/D, PSJCO805
  GSJC805A/D/E/F, PSJCO806 GSJC806B, PSJCO807 GSJC807A, PSJCOA06 GSJCA06A/C, PSJCOA09 GSJCA09A/C, PSJCOB01
  GSJCB01A, PSJCOB06 GSJCB06A, PSJCOB09 GSJCB09A, PSJCOB10 GSJCB10A.
- **W18e**: PSJAO205 GSJA205C.
- No W18b, W18c or W18d anywhere: the headings numbered so far were numbered by the rule's author. Expect W18c/W18d when
  other designers fill in the 43 `-`.

Validation, 2026-12-11. The corpus has no W18b-W18d, so two copies were edited first: PSJCO302 GSJC302A 検索条件 19 → 12,
and PXJCO163 GXJC163B 明細 4 → 6. The script then gave W18b+W18d and W18c(i)(iii)+W18d, and left the other heading OK.
A fresh agent ran this section on PSJCO405 (real) and on the PXJCO163 copy in about 7 minutes. Its findings matched the
script and the pictures:
- GSJC405A: two W18a, 47 and 52;
- GXJC163B: 明細 6 → 4;
- GSJC405B and GXJC163A: none. GSJC405B's 「>」/「v」 marks expand a row and are not headings.

Its notes are folded in above: the order when both kinds are unnumbered, the fix number for W18b-W18d, one line per
heading, an accordion that holds several areas, and extracting the pictures when W18 runs alone.

## Reporting

Group by check (W1-W18), then by sheet. Every rule here is low severity on its own unless the check
says otherwise (W18 is 中 except its 要確認 cases; a duplicate/misfiled circled section that another doc cites by number is 中; a
placeholder ID such as `XXXXｽﾞｰﾑ(XXXXXXX)` is 中 (W7d) — a bare col-54 `XXXXXXX` is not reported, W10a). When one deviation repeats across a whole sheet, report it
once per sheet with the cells listed, as each section says — these rules fire widely and a row-by-row
list buries the useful findings.
