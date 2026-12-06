# Phase 29 Test Report — PawaTuls v1 (legal suspended)

Word build/bitness: recorded at manual-test time below.
`tsc --noEmit`: clean (per-commit; use `node --max-old-space-size=8192` prefix —
default-heap tsc OOMs on the office-js typings in this shell).
`npm test`: 58 suites pass (tests/smoke.js, real assertions over transpiled
pure modules — citations, matcher, scanner grouping/blocks, endnote
numbering, cleanup transforms, converter helpers, numbering, profiles,
ordinal + run-preserving rewrites).
`npm run lint`: clean (flat `eslint.config.js`; v9 ignores `.eslintrc.json`).
`npm run build`: green via `npm.cmd` (the `npm.ps1` shim flakes with
"Object reference" errors). Fixed along the way: ts-loader `transpileOnly`
(type-check lives in tsc/test), Terser `parallel: false` (worker cloning OOMs
on the five-entry bundle), dev HTTPS certs + source maps dev-only. The dev
server also hit a Windows chokidar crash scanning `node_modules`; webpack now
ignores it (`watchOptions.ignored`) and static watching is off. Earlier
post-emit worker crashes were environmental (9GB+ free throughout); dist/
output was always complete. Use `npm.cmd` if `npm.ps1` misbehaves.

## Automated (ran 2026-10-14, no Word required)

| Suite | Command / script | Result |
|---|---|---|
| types + build | `npx tsc --noEmit`, `npm run build` | pass |
| citations + matcher | temp/check2.js (compiled `citations.ts`, `matcher.ts`) | pass: 5 systems, negatives, dense indices, confidence cap, conflict rows |
| ordinal OOXML | temp/check3.js (compiled `text.ts` helper) | pass: split shape, format preservation, superscript skip, balanced XML |
| profiles | temp/check4.js (compiled `profiles.ts`) | pass: validation matrix, round-trip stability, builtins |
| numbering | temp/check5.js (compiled `numbering.ts`) | pass: alpha/roman converters, gap/dup repair, restart untouched, `(c)`→alpha regression |
| manifest | `npm run validate` | valid |
| fixtures | make-fixtures.ps1 + check-fix.py OOXML asserts | 4 docs generated, all structural asserts pass |

## Fixtures (`decompilation/fixtures/`, generated — not committed)

- `formatting-test.docx`: mixed runs, big-red, alignments, case lines, manual
  breaks, ordinals, dashes line, empty + whitespace paras, native list, 3×2
  table (empty middle row), genuine footnote + endnote, hyperlink, comment,
  bookmark, page break, hidden text.
- `footnotes-test.docx`: superscript 1 + 12 (multi-digit), [4], (5), unmatched
  superscript 7, `___` separator, blocks incl. continuation lines, orphan 9,
  NWLR citation paragraph (citationDense path).
- `numbering-test.docx`: native list, manual 1/2/2/4, decimal prose negative.
- `pleadings-test.docx`: reserved for legal re-enable.

## Manual Word-run checklist (requires `npm start`, human clicks)

Sideload verified 2026-10-14: `office-addin-debugging start` enabled debugging,
dev server serves taskpane/commands (200), Word launched with the sideload doc.
Loopback exemption for Edge WebView is set (one-time prompt answered).
In-Word rendering and the clicks below remain manual.

Formatting (formatting-test.docx copy):
- [ ] Bold toggle on mixed selection; size +/−; Times New Roman apply
- [ ] Clear All Formatting → Normal style
- [ ] Justify; Remove Empty Paragraphs toast count (table row 2 must survive)
- [ ] UPPERCASE / Sentence case; collapse spaces; ordinals → superscript st/nd
- [ ] LF→PM and PM→LB; table→text; profiles apply/import/export
- [ ] Numbering audit finds native list + dup/gap; repair previews; apply
- [ ] Remove group spot-checks (breaks, hidden, comments, hyperlinks keep text)

Footnotes (footnotes-test.docx copy):
- [ ] Scan: 4 matches (1, 12, 4, 5), unmatched 7, orphan 9, existing 0,
  citation line capped at medium, systems line shown
- [ ] Deselect one → Convert Selected converts rest; markers gone; blocks gone
- [ ] Real footnotes in Word footnote pane; rerun converts 0
- [ ] Manual area override: select block region → re-match
- [ ] Manage Notes on formatting-test copy: genuine footnote counted, removals work

### Manual validation completed 2026-12-02

- [x] `PawaTuls` tab renders on the sideload document and survives restart
- [x] All 43 ribbon controls render; 9 groups; no duplicate IDs/functions
- [x] Review Footnotes opens the task pane (dialogs cannot call `Word.run`)
- [x] All Tools opens the task pane with Numbering (Selection/Document, Audit)
  and Profiles (Court Body, Apply, Import/Export)
- [x] Scan: 2 pasted superscript citations → 2 high-confidence matches, 0
  unmatched, 0 orphaned; blank-document rescan returns 0 with no error
- [x] Convert Selected: 2 genuine Word footnotes with correct text; source
  paragraphs and `-----` separator removed; body left with 2 sentences
- [x] Remove Notes ribbon button → confirmation dialog → Cancel leaves the
  2 footnotes and body unchanged
- [x] `tsc --noEmit`, `eslint src`, manifest validation, 23 smoke suites pass

### UI refresh, outline icons, and catalog install (2026-12-04)

- [x] Branded task panes: home hero and workspace cards, colour-coded stats and
  callouts, footnote match cards with confidence badges and evidence details,
  sticky action bar, accordion, unified toasts, and red destructive zones.
- [x] Ribbon reduced to six groups, seven visible buttons, and seven labelled
  menus; menus use `Control xsi:type="Menu"` with labelled items.
- [x] PawaTuls installed from the trusted Shared Folder catalog and shown after
  a full Word restart without running `npm start`; tab is permanent.
- [x] All 129 ribbon PNGs regenerated from Fluent System Icons **regular
  (outline)** variants by `scripts/generate-ribbon-icons.js` at 16/32/80 px,
  with transparent backgrounds, group accents, and red destructive icons.
- [x] Old filled icons persisted through manifest bumps and restarts because
  Office caches ribbon commands/images. Clearing the per-user WEF
  `TrustedCatalog` entry and `Word.RibbonCache.en-GB`, then re-adding PawaTuls
  from Shared Folder (manifest 1.1.3.0, icon URLs `?v=3`) replaced them.
- [x] Full-width Word ribbon checked: distinct outline glyphs and group colours
  for Footnotes, Court Profiles, Workspace, Format, Bulk Edit, and Objects;
  Cleanup menu items render amber outline glyphs, not solid blocks.
- [x] Ribbon image responses are cacheable; task-pane HTML/JS still sends
  `Cache-Control: no-store` so WebView2 does not reuse stale bundles.
- [x] `tsc --noEmit`, `eslint src`, `npm run build`, manifest validation, and
  all 23 smoke suites pass.

Still manual: bulk formatting/cleanup spot-checks, Remove/Endnote conversions,
and the full fixture checklist above.

Integrity (every destructive test): unrelated text/styles/lists/notes/fields/
hyperlinks/tracked changes unchanged; semantic diff, never raw-ZIP equality.

### Full functionality pass on stress and augmented fixtures (2026-12-06)

Scope: every ribbon command and task-pane workflow **except legal formatting and
Court Profiles** (suspended by instruction). Originals were never opened; every
run used a fresh copy. Harness: Word 16.01 desktop, ribbon driven by UI
Automation, results inspected/saved through Word COM, task pane driven over
WebView2 CDP (port 9222), dev server `https://localhost:3000`.

Base fixture `docs/Word_Toolkit_15_Page_Stress_Test.docx`: 215 body paragraphs
(277 with table cells), 2 tables, 1 footnote, 14 page breaks, 2 manual line
breaks, 1 section, 2 inline drawings, 2 hyperlinks, 1 bookmark, 3 superscripts,
17 empty paragraphs, 8 tabs in one paragraph.

| Area | Command | Verified result |
|---|---|---|
| Select | Tables / Empty Paras / Headings / Short Paras / Pictures | correct counts (2 / 17 / headings / short / 2) |
| Cleanup | Empty Paragraphs | 215 → 212 body paragraphs; empties 17 → 14 |
| Cleanup | Ordinals | 233 suffixes added; text unchanged |
| Cleanup | Collapse Spaces | 30 → 0 repeated spaces; 31 run-preserving patches |
| Cleanup | Tabs to Spaces | 8 tabs → 0; 19,826 characters |
| Breaks | Page Breaks / All Breaks | 14 page breaks removed, content preserved |
| Breaks | Breaks to Paras / Paras to Breaks | 215 → 217 / 215 → 211 (4 merges) |
| Objects | Hyperlinks / Pictures / Images | 2 → 0 / 2 → 0 / 50–150% applied |
| Tables | Extra Spacing / Empty Rows / Remove Tables | correct counts; unrelated content preserved |
| References | Remove Notes / Remove Endnotes / Bookmarks / Comments | correct counts; remaining notes and refs preserved |
| Footnotes | Scan Document (stress fixture) | 88 matches, 2 unmatched, 1 orphaned, 1 existing |
| Footnotes | Convert Selected | 3 footnotes; instruction paragraph stayed in body; 212 paragraphs, 2 tables, 2 drawings, 2 hyperlinks, 4 footnote refs after save |
| Numbering | Audit / Preview / Apply | 4 native, 28 manual; issues 90/91/92/95/96/154/270/271; preview edited only 90/91/154/270/271; apply repaired 5; saved body changed only at 60/124/208 (`2.`→`3.`) |
| Manage Notes | Remove Footnotes / Remove Endnotes / Endnotes → Text | 4 removed with refs 0 and structure intact; 1 endnote removed with footnote ref kept; `[1].` plus `1. Genuine endnote text.` written |

No-match commands (Empty Lines, Hidden Text, Drop Caps, Frames, Horiz Lines,
Text Boxes, Controls, Column Breaks, Section Breaks) made no false changes on
the base fixture.

Augmented fixture (39 paragraphs, 4 sections, 2 comments, 2 hidden runs, drop
cap + frame, `pBdr` rule, 6 breaks, content control, text box, field, footnote,
endnote, table), one fresh Word session per case:

| Command | Expected | Observed |
|---|---|---|
| Empty Lines | remove 2 manual breaks, keep page/column | `br` 6 → 4, page 1, column 1 |
| Hidden Text | remove 2 vanish runs | `vanish` 2 → 0, text gone |
| Drop Caps | remove drop-cap frame | frames 2 → 1, `dropCap` 1 → 0, letter kept |
| Frames | remove regular frame | frames 2 → 1, drop cap kept |
| Horiz Lines | remove 2 rule paragraphs | 39 → 37, `pBdr` 1 → 0 |
| Text Boxes | remove text box and content | `txbx` 1 → 0, text gone |
| Controls | unwrap control, keep text | `sdt` 1 → 0, CONTROL-TEXT kept; Word re-serialized the DATE field (`fldSimple` → complex), result text kept |
| Column Breaks | remove column break, keep page break | column 1 → 0, page 1 |
| Section Breaks | merge 4 sections | 4 → 1 |
| All Breaks | remove page/column/sections, keep manual | sections 1, page 0, column 0, `br` 4 |
| Comments | remove 2 comments | 2 → 0, anchored text kept |
| Fields to Text | unlink field, keep result | `fldSimple`/`fldChar` 0, "Field value" kept |

Fixes made during the pass:

- `rewriteTextPreservingRuns` no longer injects Word's trailing paragraph mark
  (regression test added).
- Missing `context.sync()` before reading `paragraphs.items` in Collapse
  Spaces, Ordinals, and numbering repair.
- Numbering repair is segmented by contiguous manual runs; blank paragraphs do
  not split a segment, body text does, and repairs never cross a boundary.
- Document-scope OOXML rewrites use one body-package round-trip; selection scope
  batches paragraphs. Table-cell borders are preserved and header/footer
  breaks are no longer counted.
- Scanner: multi-run superscript digits are grouped only when text-adjacent;
  markers inside detected blocks are excluded; loose block starters require a
  separator or user-selected area; continuation merging is conservative;
  parenthetical year ranges are ignored; year-led law-report citations are
  neither blocks nor markers (`[2020] 15 NWLR…`).
- Endnotes → Text reads numbering from body `endnotePr` instead of the note
  item index.
- Confirm-gated commands show a result dialog; headless commands stay silent.

Re-scan `decompilation/fixtures/footnotes-test.docx`: 4 matches (1, 12, 4, 5),
unmatched marker 7 only, orphaned block 9 only, 0 existing notes; citation line
capped at medium; systems Academic Bracket (2) and Nigerian Law Reports (1).
Stress-fixture scan was unchanged at 88/2/1/1 after the scanner changes.

Automated: `npm.cmd test` 58 suites pass, `tsc --noEmit` clean, `eslint src`
clean, `npm run build` green, manifest valid.

### Ribbon feedback, Ordinals correction, and compact dialogs (2026-12-06)

Scope: ribbon completion feedback and confirmation/result popups, plus ordinal
suffix validation. Legal formatting and Court Profiles remain suspended by
instruction. Word 16.01 desktop, dev server `https://localhost:3000`.

Changes:

- Every content-changing ribbon action now ends in a result dialog that names
  the feature and reports counts. Commands that return only a changed count
  report that; Ordinals and Collapse Spaces also report found/skipped and the
  affected page span. Selection-only commands stay silent because the moved
  selection is the feedback.
- Ordinals validates English suffixes (11-13 -> `th`, otherwise last digit
  1/2/3 -> `st`/`nd`/`rd`, else `th`). Malformed suffixes such as `1rd`, `2st`,
  `3th`, `11st`, `12nd`, `13rd`, `21th`, `112nd`, and `113rd` are corrected.
  Corruption inside an already-superscript suffix run is repaired in place,
  including when the digits and suffix sit in separate runs. Cross-run ordinals
  whose suffix is not superscript are reported as skipped rather than silently
  changed.
- Confirmation and result dialogs were compacted: 340px card, 12/14px padding,
  smaller type scale, 24% width, 26%/22% height. Cancel remains the first
  confirm action; result mode still has a single Close button.
- Selection text commands flash the first and last changed paragraph, then
  restore the original selection. The visual step is best-effort and cannot
  fail an edit that already succeeded.

Verified on a generated three-page fixture with 17 ordinals covering same-run,
in-place superscript, and cross-run malformed suffixes:

- Result: 17 found, 17 changed, 11 invalid suffixes corrected, pages 1-3.
- All 17 suffix runs were superscript after the run; all document text matched
  the expected `1st/2nd/3rd/11th/.../113th` forms.
- Selection `0-267` was restored and vertical scroll returned to the top
  (0% -> 1%) after flashing the changed pages.
- Confirm popup for Page Breaks rendered without clipping at the reduced size;
  Cancel closed it and the fixture retained all 15 pages.

Automated: `npm.cmd test` 58 suites pass, `tsc --noEmit` clean, `eslint src`
clean, `npm run build` green, manifest valid (`1.1.4.0`).
