# Phase 29 Test Report — PawaTuls v1 (legal suspended)

Word build/bitness: recorded at manual-test time below.
`tsc --noEmit`: clean (per-commit; use `node --max-old-space-size=8192` prefix —
default-heap tsc OOMs on the office-js typings in this shell).
`npm test`: 23 suites pass (tests/smoke.js, real assertions over transpiled
pure modules — citations, matcher, converter helpers, numbering, profiles,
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
