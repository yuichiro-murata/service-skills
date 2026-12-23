---
name: rev-program-review
description: Entry point for a full REV of ONE program's design-doc workbook (機能定義書/画面設計書/ﾁｪｯｸ処理設計書/更新条件表/帳票設計書/ﾌｧｲﾙ出力仕様書). Instead of unconditionally running every check, it first presents the 10 single-program check skills as a checkbox list (AskUserQuestion, multiSelect) so the user picks which checks to run BEFORE any dumping or analysis starts, then runs only the selected ones — each as two independent passes whose findings are cross-checked — and reports their findings as a single merged report. Use whenever the user asks to REV/レビュー a design-doc workbook without naming the specific checks they want — in that case do NOT launch the individual check skills directly. Skip the checkbox prompt only when the user already named the checks, or explicitly asked for 全部/all/フルREV.
---

# rev-program-review

Runs a REV of one program's design-doc workbook with a **user-selected scope**. The 10 checks below
are individually expensive (each dumps and re-reads a large workbook, several also read WG-folder
DB-layout files and the 01_Doc common-design workbooks), so running all of them when the user only
wanted two wastes a lot of time and tokens. Ask first, then run only what was selected.

## The 10 single-program check skills

| # | skill | what it checks |
|---|-------|----------------|
| 1 | `design-doc-internal-consistency` | 内部相互参照（ｲﾍﾞﾝﾄ⇔処理概要、ﾚｽﾎﾟﾝｽ/画面項目ID/ﾁｪｯｸID登録、他ｻﾌﾞｼｽﾃﾑのﾒｯｾｰｼﾞID、画面3点一致（Hidden項目のⅥ記載を含む）、排他制御）＋処理/ﾁｪｯｸ順⇔ﾎﾞﾀﾝ順、区分名称の09.区分名称突合、画面ｲﾒｰｼﾞｼｰﾄ⇔画面設計書、本文中の参照・※n、複製の片側修正、必須/文字種ﾁｪｯｸ⇔Ⅴ、ｻﾌﾞﾌﾟﾛ引数・遷移ﾊﾟﾗﾒｰﾀ（未使用引数・空値と省略不可・判定の重複を含む）、XJC_共通処理との照合、区分別制御表、Ⅴのｲﾍﾞﾝﾄ別値とⅣ、ﾘｽﾄの並び・列挙の順とⅢ、権限ﾁｪｯｸ（更新ｲﾍﾞﾝﾄ・No.1）、処理概要の条件⇔詳細、参照先がその場面で取得できるか、空になりうる値の流れ（存在ﾁｪｯｸ・比較・合計）、流用元・同種機能との比較（NCRN修正の未反映・代替値・ﾁｪｯｸ・定義） |
| 2 | `design-doc-io-table-check` | Ⅲ．入出力定義（CRUD一覧）の双方向網羅性 — 最重量・最高収穫のチェック |
| 3 | `xlsx-db-column-check` | 参照ｶﾗﾑがﾃｰﾌﾞﾙﾚｲｱｳﾄに実在するか＋**画面の桁数とﾃｰﾌﾞﾙﾚｲｱｳﾄの桁数の整合**＋ｺｰﾄﾞ/名称の二重保持ｱﾝﾁﾊﾟﾀｰﾝ(名称がLabelの場合のみ指摘)＋検索条件のTXJAM100保存漏れ＋SQLの意味（NULL比較・COUNT・LEFT JOIN・存在ﾁｪｯｸ・状態ｸﾞﾙｰﾌﾟ・$$除外・停止日時・1件と主ｷｰ・EXISTS・TIMESTAMP範囲・GROUP BY・ｿｰﾄ一意・共通ｺｰﾄﾞﾏｽﾀのｷｰ/ﾎﾞﾃﾞｨと02設定値）＋開発側(BA〜CZ)のSQL⇔設計の記載 |
| 4 | `naming-standard-compliance` | 各ID採番規則・ﾍｯﾀﾞｰ情報・表紙 |
| 5 | `update-condition-completeness` | 更新条件表の網羅性（NOT NULL/主キー/共通項目の設定漏れ、登録日時のUPDATE上書き、更新概要の書式、※DELETE→INSERT の記載、ﾕﾆｰｸｷｰ単位の重複、同じｲﾍﾞﾝﾄで削除する行に当たるﾁｪｯｸ、主ｷｰなし表のUPDATEが複数行に当たる、洗替DELETEが更新条件の範囲（1ヶ月分など）をｷｰにしていない、書き込むﾃｰﾌﾞﾙのﾚｲｱｳﾄのｷｰ定義（PK列のnotnull空・ﾁｪｯｸ処理の重複ﾁｪｯｸをDBが裏付けていない・旧ﾃｰﾌﾞﾙより狭いｷｰ ほか）） |
| 6 | `report-design-check` | 帳票設計書（帳票一覧登録、Ⅱ．帳票仕様の記入漏れ、参照先ｴｲﾘｱｽ、取得項目⇔印字項目） |
| 7 | `design-doc-formatting-consistency` | ﾌｫﾝﾄｻｲｽﾞ/ｾﾙ結合のブレ（体裁の衛生） |
| 8 | `design-doc-typo-check` | 日本語の誤字脱字・変換ミス |
| 9 | `file-output-spec-check` | ﾌｧｲﾙ出力仕様書（ﾌｧｲﾙID一貫性、ﾌｧｲﾙ一覧登録、Ⅱ．ﾌｧｲﾙ出力仕様の記入漏れ、共通ﾀﾞｳﾝﾛｰﾄﾞ注釈、画面項目ID番台/登録、ﾍｯﾀﾞｰ⇔明細、明細の参照先、編集方法、ﾌｧｲﾙﾚｲｱｳﾄ一致） |
| 10 | `design-doc-writing-rules` | ｾﾙﾌﾁｪｯｸ記述ﾙｰﾙ（Ⅴ項目定義：大文字変換/ﾎﾞﾀﾝIDは共通XJZ/SJZ優先/選択□/No/TextBox桁数・文字種、項番の飛び・重複、取得件数の末行記載、ﾚｽﾎﾟﾝｽ表記、画面名＋画面ID、ｽﾞｰﾑ名・IDと台帳、他機能名とﾌｧｲﾙ名、工程管理の並び順（数量・ﾛｯﾄ・ｿｰﾄ）、書きかけ記号・旧用語・ﾕｰｻﾞｰID→作業者ｺｰﾄﾞ、明細項目の(1-N)、大項目間の空行、変更履歴・色の付け漏れ、画面ｸﾘｱのﾒｯｾｰｼﾞ、ｽﾞｰﾑ後のﾌｫｰｶｽ、非活性名称の黒文字、ｱｺｰﾃﾞｨｵﾝ見出しのTAB順） |

Checks 5, 6 and 9 are narrower than the rest in one specific sense: each applies only when the
workbook has the sheets it reads. A program with no `更新条件表(*)` sheet (a pure 照会 screen), no
`帳票設計書(*)` sheet, or no visible `ﾌｧｲﾙ出力仕様書(*)` sheet has nothing for that check to do —
still offer it, but if the user selects it and the sheets aren't there, say so in one line in the
merged report rather than running an empty analysis — and still run it when the workbook has only
**hidden** sheets of that type, which it handles (one 【非表示】 line for a leftover, a 【非表示】 review otherwise).

**An answered findings list is not a REV request.** When the user hands back a returned 指摘一覧 (対応結果
filled in, `*_ｺﾍﾞﾙｺ編集.xlsx`) and asks to confirm the answers or look for remaining issues, use
`rev-followup-check` instead of this skill: it diffs the base and current versions and traces the changes, which a
full REV of the current version does not do.

WG-folder-scoped comparison skills are **not** part of this menu — bundle those in only when the
user's request is itself folder-scoped, or they explicitly ask for them.

## Step 1 — 対象ワークブックの確定

Resolve which workbook is being reviewed (a program ID, a path, or the IDE selection). If the target
is genuinely ambiguous, ask for it in the same `AskUserQuestion` call as the scope question below —
don't burn a separate round trip.

## Step 2 — チェック項目の選択（チェックボックス）

Call `AskUserQuestion` with **three `multiSelect: true` questions** — the tool allows at most 4
options per question, so the 10 checks are split 4 + 3 + 3. Present them exactly like this (labels in
Japanese, since the reviewers work in Japanese) — keep this grouping and this option order:

- Question 1 — header `整合性`, question「実施するチェックを選択してください（複数選択可）」
  - 「Ⅲ．入出力定義（CRUD）網羅チェック (推奨)」— `design-doc-io-table-check`
  - 「設計書内部の相互参照チェック (推奨)」— `design-doc-internal-consistency`
  - 「DBカラム実在・桁数整合チェック」— `xlsx-db-column-check`
  - 「ID採番・記述ルール準拠チェック」— `naming-standard-compliance`
- Question 2 — header `更新・帳票`, question「更新条件表・帳票・ﾌｧｲﾙ出力のチェックを選択してください（複数選択可）」
  - 「更新条件表の網羅チェック（NOT NULL/主キー/共通項目）」— `update-condition-completeness`
  - 「帳票設計書チェック」— `report-design-check`
  - 「ﾌｧｲﾙ出力仕様書チェック」— `file-output-spec-check`
- Question 3 — header `記述・体裁`, question「実施する記述ルール・誤字・体裁チェックを選択してください（複数選択可）」
  - 「誤字脱字チェック」— `design-doc-typo-check`
  - 「フォントサイズ・セル結合のブレチェック」— `design-doc-formatting-consistency`
  - 「記述ルールチェック（ｾﾙﾌﾁｪｯｸ観点）」— `design-doc-writing-rules`

All three questions go in **one** `AskUserQuestion` call, so all 10 checkboxes appear in a single
prompt. When the target workbook has already been identified and you can see it has no
`更新条件表(*)`, no `帳票設計書(*)` or no visible `ﾌｧｲﾙ出力仕様書(*)` sheet, say so in that option's
`description` (「本ﾌﾞｯｸに帳票設計書ｼｰﾄなし」) rather than dropping the option — the absence is itself
information the reviewer may want to question.

Put the skill name in each option's `description` alongside a one-line summary of what it finds, so
the user can tell the options apart without knowing the skill names by heart. The user can select
none in a group — that group's checks are simply skipped.

### 「Other」の扱い

"Other" lets the user type a scope in free text. Two cases, and they mean opposite things:

- **Other with text** — honor exactly what they typed for that group, even if it names a check from
  another group or narrows the scope further ("入出力定義だけ", "画面項目の順序だけ見て").
- **Other selected but left empty** — read it as "この観点は実施しない": skip **every** check in
  that group, list them under 未実施 in the report, and don't ask again. It is the deliberate way to
  opt a whole group out, so treat it exactly like selecting nothing in that group — never as a
  prompt to re-ask, and never as a reason to fall back to running the group's checks.

If **all three** groups end up with no check to run (nothing selected, or empty "Other"), there is
nothing to review: stop, state plainly that no check was run and that the workbook was not dumped,
and do not fall back to running all 10.

### プロンプトを省略してよいケース

Skip Step 2 and go straight to Step 3 when:

- The user already named the checks ("入出力定義と誤字だけ見て", "誤字チェックして") — run exactly those.
- The user explicitly asked for everything ("全部", "フルREV", "全チェック", "all") — run all 10.
- The user invoked one check skill directly by name — that skill runs standalone; this skill isn't involved.
- `AskUserQuestion` is unavailable (non-interactive / batch / subagent context) — fall back to all 10
  and **state in the report** that the full set was run because the scope couldn't be asked.

Re-ask the scope for each **new** REV request; a selection made for one workbook does not carry over
to the next one unless the user says "同じ観点で" or similar.

## Step 3 — 選択されたチェックの実行

1. **Run the prep script once, before launching anything** — it does all the shared work in one command:

   `python _shared/scripts/rev_prep.py <workbook.xlsx> <scratch>/<PID> --checks <selected, or all>`

   It writes `MANIFEST.md` (also printed) with every path the agents need: the live dump (**hidden sheets included**) and its reading copy (`read/`), the line
   ranges to read each sheet and SKILL.md in, the digest, `_HIDDEN.txt`, the per-sheet `dead=`/`partial=` counts, the indexes and lookups the selected checks use, the
   画面項目辞書 subsets, the script scans (`scans/`), the pictures (`img/`) and the table layouts (`layouts/`). About 15-60 s: only
   books that changed since the last build are read again (`book_cache.py`, `live_dump.py`'s store). The first run on a machine, and
   the first after these scripts change, takes about 3-4 minutes - run it in the background then. Workbook outside
   `01_Doc\08_機能定義書\<WG>` (a copy, an SVN `cat`): add `--wg-dir <that WG folder>`. A step listed under 「失敗」 is run by hand:
   the table below names its script. `*画面ｲﾒｰｼﾞ*` sheets are dumped too; only `詳細設計*` is skipped.
   - The dump is `live_dump.py` (validated cell for cell against Excel COM; no Excel needed, and it does not touch an Excel the
     user has open). Use the COM script in `_shared/xlsx-excel-com-dump.md` only when it fails on a workbook.
   - These files ship **inside this plugin** (`<plugin root>/skills/_shared/`), not under `~/.claude/skills/`. If the path does
     not resolve, glob `**/rev-skills/**/skills/_shared/scripts/rev_prep.py`; of several copies take the git-tracked
     marketplace one (`.claude/plugins/marketplaces/rev-skills/plugins/rev-skills/...`), since `.claude/plugins/cache/...`
     can be older.
   - When editing a skill, bump `version` in `.claude-plugin/plugin.json` in the same commit: the cache is keyed on it, and an
     unchanged version never reaches the installed copy.
2. **What the prep builds, and for whom** (paths are in the manifest; do not rebuild or re-check them by hand):

   | Artefact | Script | For |
   |---|---|---|
   | 画面項目辞書 index + subset, one per dictionary file the program's IDs route to | `build_dict_index.py` | internal (screen-item IDs), writing (W1b: the `_共通` one), report, file |
   | 区分名称 index | `build_kbn_index.py` | internal (check 11) |
   | parameter index | `build_param_index.py` | internal (checks 12, 18) |
   | relation index (WG folders holding `XJC_ｼｽﾃﾑ共通設計書.xlsx`) | `build_relation_index.py` | internal (check 19) |
   | program-name list | `build_program_list.py` | writing (W8), internal (check 12) |
   | screen-name list | `build_screen_list.py` | writing (W5); its `NON-SCREEN-ID` / `HEADER-MISMATCH` lines go in naming's prompt |
   | zoom list | `build_zoom_list.py` | writing (W7) |
   | 入力可文字種 table → `scans/kind.txt` | `build_kind_table.py`, `kind_consistency.py` | writing (W1f) |
   | `scans/marking.txt`, `scans/accordion.tsv` | `marking_scan.py`, `accordion_tab_scan.py` | writing (W12-W14, W18) |
   | `scans/fills.tsv` | `sheet_fills.py` | internal (check 14 d) |
   | `scans/format.pkl` | `format_extract.py` | formatting |
   | `layouts/` (`INDEX.tsv`, one folder per layout file) | `layout_dump.py` | column, update, io |
   | `outline.txt` (section headings of every sheet, with rows) | `rev_prep.py` itself | any check that only looks things up in a sheet |
   | corpus text of the PHASE books | `corpus_text.py` | typo (is it house usage?); any check may search it |
   | the masters stored for `live_dump.py` (07, 04, 05, 02, 06-0x …: `WARM` in `rev_prep.py`) | `live_dump.py --warm` | every check that reads one |
   | `img/` (`index.tsv`, `covered.txt`, PNGs) | `extract_images.py` | internal (checks 5, 13), writing (W17, W18) |

   Both passes read the same scans: the scripts are deterministic, so a second run would only repeat them. Judging their
   candidates stays each pass's own work. The manifest's 「該当時だけ読む節」 says whether internal check 19 and column S14
   apply; copy those lines into the prompt of the agent concerned.
3. Run the selected checks as one combined pass — in parallel background agents when there are
   several, **twice over** (Step 3.2 below: two independent passes per check by default). Follow each selected skill's own SKILL.md as the authority for how that check is done;
   this skill only decides *which* checks run. **Each agent's prompt must say**: first turn
   `MANIFEST.md` (give its path), second turn `_shared/agent-guide.md` (not `xlsx-excel-com-dump.md`) together with its whole SKILL.md,
   by the line ranges the manifest lists, then the sheets in batches as the guide says (the reviewed ones whole, look-up ones by rows). The manifest names
   the reading copy, the dump, digest, `_HIDDEN.txt`, scans, pictures, index/lookup paths and the `dead=`/`partial=` counts, and
   `07.共通項目取得.xlsx` for `xlsx-db-column-check` S5. Also say its own work folder (`<scratch>/<PID>/work_<check>_pass<n>`, where it keeps
   `progress.md` as the guide says), which sheets are hidden,
   and that the workbook must never be saved. Do not tell the
   formatting agent to load read-only: its scan needs `merged_cells`, which `read_only=True` lacks. The orchestrator itself
   reads `agent-guide.md`; `xlsx-excel-com-dump.md` only when it has to fall back to COM.
4. Do **not** post a status update as each agent finishes. Wait until every check in the batch has
   completed, then compose and post **one** merged report.

## Step 3.2 — 2回レビュー（既定）

One run of a check does not find everything the same rules can find: the reviewer has seen a second
REV of an unchanged workbook raise findings the first missed, and my-review-skills measured only
6–7 割 overlap between two runs (PXJCO124, 206 findings in the union). So every selected check runs
as **two independent passes** (組1 / 組2), and the overlap doubles as a credibility signal for
Step 3.5.

- **Independent.** Both passes get the same dump, digest, `_HIDDEN.txt` and index paths (the
  pre-launch work in steps 1–2 is done **once**), but neither sees the other's result: separate
  agents, separate result files (`<check>_pass1.md` / `_pass2.md`), and the pass-2 prompt never
  quotes pass 1. Launch both passes together; when the batch would be too large to run at once,
  launch every pass 1, then every pass 2 — still without handing pass 1's output on.
- **Different reading order.** Pass 1 reads the workbook front to back as the check's SKILL.md
  describes. Pass 2's prompt adds one instruction: work through the sheets (and, inside a long
  sheet such as Ⅴ/Ⅵ or 処理概要, the 大項目) **from the last to the first**, so attention runs out
  in a different place. Same rules, same output format — nothing else changes.
- **One pass is enough for** `design-doc-formatting-consistency` (its scan is a script; a second
  run returns the same list). Every other check runs twice.
- **Single pass on request.** Run once only when the user asks for it in words (「1回で」「急ぎで」
  「2回はいらない」), and say 「1回のみ実施」 at the top of the report.
- **Merge before verifying.** Pool the two passes per check and pair up findings that cite the same
  cell (or, for a finding without a cell, the same item/table/ID) and make the same claim. Keep one
  line per pair — the clearer wording, every cell either pass cited — and tag each line
  **両方** (both passes) or **片方** (one pass). Two findings on the same cell that make *different*
  claims are not a pair: keep both, each 片方. Findings of different checks are merged as before
  (Step 4), after this per-check merge.

## Step 3.5 — 報告前の裏取り（orchestrator が自分でやる）

The agents hand back findings; the orchestrating session is what stands behind them. Before writing
the merged report, re-verify every finding **against the original workbook**, in the orchestrator's
own turn. Start with the 2回レビュー tag, then three failure modes recur, and the reviewer will ask
about them — on the `PXJCO124` REV the user's very next message after the report was
「取り消し線加味して誤指摘ないか確認して」:

0. **片方 findings.** A finding only one pass raised is either a real one the other pass missed or a
   misreading. Settle each one: read the cited cells (and the comparison basis) in the original, and
   check the claim against the rule in that check's SKILL.md as if you were a third reviewer. Keep it
   if the cells and the rule bear it out; withdraw it otherwise, with the reason in one line. Do not
   withdraw a finding *because* the other pass missed it — missing is exactly what the second pass
   is for. A 両方 finding still goes through 1–3 below (both passes can read the same struck cell).

1. **Strikethrough / gray-out.** For every cell a finding cites — the cited cell **and the cells
   used as the comparison basis** — re-read the original with openpyxl (`fast_load()` + `classify()` of `_shared/scripts/live_dump.py`, one load for all cells) and classify it
   `LIVE` / `PARTIAL` / `DEAD`. A finding whose evidence turns out to be struck text is withdrawn.
   The shared live dump already removes struck text, so agents working from it are usually safe, but
   an agent that consulted `_DELETED_DIGEST.txt` may have reasoned about dead content, and a
   `PARTIAL` cell's live remainder can differ from what the agent quoted. Also grep the digest for
   each finding's key term: if the term appears **only** as deleted content, the "missing X" finding
   is really "X was deliberately removed". On `PXJCO124` this pass confirmed all 19 findings' cells
   were live, and it *strengthened* two of them — `[184,8]`/`[184,14]` proved to be `PARTIAL` while
   the stale `[184,21]` was fully `LIVE` (an obvious delete-the-name-but-not-the-value slip), and
   `[1054,5]` proved to have been edited recently without adding the events it was missing.
2. **Template boilerplate.** A finding of the shape "this cell/column/row is blank" on a
   shared-template sheet must be measured across the sibling workbooks in the same PHASE folder
   before it is reported. Two `PXJCO124` findings died this way (0 of 28 and 27 of 28 — see
   `naming-standard-compliance`'s 表紙 section for the specifics). One openpyxl pass over the folder
   settles it and takes under a minute. **Apply the same to header-row observations** — a right-hand
   (`3D`) header copy reading `-` was raised 15+ times on the PSJCO501 REV, yet ~115 of 323 PHASE2
   sheets do it; only a copy that *contradicts* the left one is a finding.

3. **Hidden content.** Merge duplicate 【非表示】 lines (one per hidden sheet, by the owner `agent-guide.md`
   names), and write that line yourself for a leftover/withdrawn hidden sheet whose owning check was not
   in the run. Look every cited cell up in `_HIDDEN.txt`: a finding on a hidden sheet or in a
   hidden row/column must start with `【非表示】` and be at least 要確認, and a finding whose only
   evidence of "this exists" is hidden content is wrong the other way round (`agent-guide.md`, "Hidden
   sheets, rows and columns"). Fix the label or the verdict here rather than sending it back.

State the outcome of this pass in the report. "取り消し線を加味した結果、誤指摘は0件" is itself
information the reviewer wants, and it is what lets them trust the rest of the list. Report the
2回レビュー numbers in the same place, per check and in total: 両方 n件 / 片方 n件（裏取りで採用 n・撤回 n）
— e.g. 「2回レビュー: 両方 14件、片方 9件（採用 6・撤回 3）」 — and list the withdrawn 片方 findings
with their reasons, so the reviewer can see what the second pass added and what it cost.

## Step 4 — 報告

One combined report, findings grouped by check, with the selected scope stated at the top so the
reader knows what was and wasn't looked at — e.g.:

```
## REV結果: PXJCO201_処置指示登録
実施チェック: Ⅲ．入出力定義(CRUD)網羅 / 設計書内部の相互参照 / 更新条件表の網羅 / 誤字脱字
未実施: DBカラム実在 / ID採番・記述ルール / 帳票設計書 / フォントサイズ・セル結合
実施回数: 2回（独立に実施し突合）
```

Never imply the workbook passed checks that weren't run.

## Step 5 — Excel 指摘一覧への出力

Reviewers routinely ask for the merged report as a workbook ("Excel一覧に出力して"), so offer it once
at the end of Step 4. **When they accept, read `report-xlsx.md` in this skill's folder** and follow it
exactly — file location (`Downloads`, not the design-doc tree), layout, the A1-notation `セル位置`, the
text-format `指摘ID`, row heights, and render-to-PNG verification. It is kept out of this file so a REV
that never exports does not pay for it.
