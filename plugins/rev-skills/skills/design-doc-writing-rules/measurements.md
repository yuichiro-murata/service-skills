# W12-W18: corpus counts, known locations and validation runs

Snapshots of the dates given; cells drift. Not rules: the rules are in `SKILL.md`. Grep this file for the program ID under
review; the counts are for judging how common a shape is.

## W12

Measured 2026-12-07 over the 129 工程管理 PHASE1-3 books: 1,666 sheets including hidden non-leftover sheets, and
2,515 headings judged. 2,163 are OK. The other 352 are candidates in 95 books and 250 sheets:

| Gap found | Candidates |
|---|---|
| 1 row | 250 |
| 3 or more rows | 68 (3行 40, 4行 20, 5行 4, 6行 1, 7行 1, 11行 2) |
| 0 rows under a shape | 32 |
| 0 rows | 2 |

By sheet: 画面設計書 139, 機能定義書 110, ﾁｪｯｸ処理設計書 41, ﾌｧｲﾙ出力仕様書 32, ﾌｧｲﾙ入力仕様書 16, 帳票設計書 9.

## W13

Measured 2026-12-07 (129 books): 8,499 struck blocks, of which 8,183 have a memo on a row of the block. The other
316 are candidates in 50 books and 154 sheets: 266 are 語の削除・変更 and 50 are 行削除. 107 of them have a memo on
the neighbouring row. Two books give most of the candidates:
- `PXJCO152`: 48.
- `PSJAO501`: 41, mostly an unrecorded 設備→資源GRP rename across GSJA501B/C. Its 表紙 `[96,25]` records the rename
  for GSJA501E only.

## W14

Measured 2026-12-07 (129 books). The dated memo rows break down as:

| Kind of memo row | Rows |
|---|---|
| coloured | 66,246 |
| row-black, before the sibling and renumbering filters | 8,266 |
| replace-black, before the date gate | 176 |
| struck only (a deletion) | 14,300 |

54 candidates remain, in 20 books and 31 sheets: 13 replace-black and 41 row-black.

## W15

Measured 2026-12-07 over the 画面設計書 Ⅳ of the 129 books: 176 画面ｸﾘｱﾎﾞﾀﾝ events in 95 books. 146 have no
message. 30 have one, in 19 books and 30 sheets:
- PH1/PH2: `PSJAO203` GSJA203B `[977]`; `PSJAO241` GSJA241B, all three tabs; `PSJAO401` GSJA401B `[881]` and
  GSJA401F `[558]`; `PSJAO702` GSJA702A `[146]`; `PXJAO233` GXJA233B `[388]` and GXJA233C `[108]`; `PXJCO906`
  GXJC906A `[436]` and GXJC906B `[650]`; `PXJCO313` GXJC313A `[548]`.
- PH3: `PSJAO205` GSJA205B/D; `PSJCO402` GSJC402A `[377]` and GSJC402B `[170]`; `PSJCO801` GSJC801B; `PSJCO802`
  GSJC802B/C; `PSJCO806` GSJC806A; `PSJCOA06` GSJCA06B; `PSJCOA09` GSJCA09B/D/F; `PSJCOB02` GSJCB02A; `PSJCOB06`
  GSJCB06A; `PSJCOB07` GSJCB07A; `PSJCOB09` GSJCB09B; `PSJCOB10` GSJCB10B/C.

## W16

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

## W17

Measured 2026-12-07:
- Text: no design cell in the 129 books pairs 非活性 with a colour word or says 灰色文字.
- 画面設計書: 219 of the 220 visible sheets draw Ⅰ as a picture. None of the 10,061 cells above Ⅱ has gray text.
- 画面ｲﾒｰｼﾞ sheets: 74 gray cells, all of them `PSJAO241`'s unselected tabs.
- Pictures: five were sampled, and all draw disabled and name fields black on gray: `PXJCO128` GXJC128B, `PSJCO305`
  GSJC305A, `PXJCO163` GXJC163B, `PSJCOB10` GSJCB10B, `PSJAO401` GSJA401A.

## W12-W17 validation

Validation of W12-W17, 2026-12-07, on two books not used above (`PSJCO306`, `PSJCO502`): the scan ran in 1.6-1.9 s and
gave W12 2 (both 1-row gaps, `GSJC306A` `[63,2]`, `GSJC306B` `[25,2]`) and W13 5, all real; an independent re-count
matched it exactly. W14-W17 gave none (3 画面ｸﾘｱ events, 12 zoom events, 3 pictures read). The wording fixes above
(shapes beside a heading, memos of the same edit elsewhere, numbered rows, line breaks in item names, sub-screen
buttons, frameless gray buttons) come from that run.

## W18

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

## W18 validation

Validation, 2026-12-11. The corpus has no W18b-W18d, so two copies were edited first: PSJCO302 GSJC302A 検索条件 19 → 12,
and PXJCO163 GXJC163B 明細 4 → 6. The script then gave W18b+W18d and W18c(i)(iii)+W18d, and left the other heading OK.
A fresh agent ran this section on PSJCO405 (real) and on the PXJCO163 copy in about 7 minutes. Its findings matched the
script and the pictures:
- GSJC405A: two W18a, 47 and 52;
- GXJC163B: 明細 6 → 4;
- GSJC405B and GXJC163A: none. GSJC405B's 「>」/「v」 marks expand a row and are not headings.

Its notes are folded in above: the order when both kinds are unnumbered, the fix number for W18b-W18d, one line per
heading, an accordion that holds several areas, and extracting the pictures when W18 runs alone.
