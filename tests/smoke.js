/* tests/smoke.js — real automated tests for pure modules (ChatGPT review item).
 * Transpiles the dependency-safe subset of src/ (no Word runtime executes)
 * and runs node:assert suites. Run: npm test
 */
"use strict";

const fs = require("fs");
const os = require("os");
const path = require("path");
const assert = require("assert");
const ts = require("typescript");

const ROOT = path.join(__dirname, "..");
const SRC = path.join(ROOT, "src");
const FILES = [
  "shared/types.ts",
  "shared/wordUtils.ts",
  "footnotes/citations.ts",
  "footnotes/matcher.ts",
  "footnotes/converter.ts",
  "footnotes/scanner.ts",
  "footnotes/notes.ts",
  "formatting/font.ts",
  "formatting/paragraph.ts",
  "formatting/removal.ts",
  "formatting/numbering.ts",
  "formatting/profiles.ts",
  "formatting/text.ts",
];

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "pawatuls-tests-"));
const cache = new Map();

function load(rel) {
  if (cache.has(rel)) {
    return cache.get(rel);
  }
  const file = path.join(SRC, rel);
  const source = fs.readFileSync(file, "utf8");
  const { outputText } = ts.transpileModule(source, {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2020 },
    fileName: rel,
  });
  const module = { exports: {} };
  const localRequire = (request) => {
    if (request.startsWith(".")) {
      const resolved = path.normalize(path.join(path.dirname(rel), request));
      const withExt = resolved.endsWith(".ts") ? resolved : resolved + ".ts";
      return load(withExt);
    }
    return require(request);
  };
  new Function("module", "exports", "require", outputText)(module, module.exports, localRequire);
  cache.set(rel, module.exports);
  return module.exports;
}

let passed = 0;
function check(name, fn) {
  fn();
  passed++;
  console.log("ok -", name);
}

// ─── citations ─────────────────────────────────────────────────────────────
{
  const C = load("footnotes/citations.ts");
  const has = (text, system) => C.classifyParagraph(text).some((x) => x.system === system);
  check("citations: reporters", () => {
    assert.ok(has("[2020] 15 NWLR (Pt. 1721) 123", "Nigerian Law Reports"));
    assert.ok(has("[2021] LPELR-55302(CA)", "Nigerian Law Reports"));
  });
  check("citations: statutes/neutral/authordate", () => {
    assert.ok(has("Section 175(1) of the Companies and Allied Matters Act 2020", "Statutes"));
    assert.ok(has("[2019] UKSC 42", "Neutral Citations"));
    assert.ok(has("(Adeyemi 2021)", "Author-Date"));
  });
  check("citations: oscola/bluebook/chicago/mla/ibid", () => {
    assert.ok(has("Smith, \u2018Contract Law\u2019 (2021)", "OSCOLA"));
    assert.ok(has("410 U.S. 113 holds.", "Bluebook"));
    assert.ok(has("Adeyemi, Bola. Contract in Nigeria. Lagos: Printwell, 2021.", "Chicago"));
    assert.ok(has('"Things Fall Apart," Research, vol. 12', "MLA"));
    assert.ok(has("Ibid., at 45.", "Ibid Chain"));
  });
  check("citations: plain negative + density", () => {
    assert.strictEqual(C.classifyParagraph("Plain body text, nothing special.").length, 0);
    const sum = C.detectCitationSystems(["Ibid.", "[2020] 15 NWLR (Pt. 1721) 123"]);
    assert.deepStrictEqual(sum.denseParagraphs, [0, 1]);
    assert.deepStrictEqual(sum.listDense, [1]);
  });
  check("citations: signals + shorthand", () => {
    const s = C.detectReferenceSignals("See Smith (2021) and Jones et al. Ibid.");
    assert.ok(s.hasYear && s.hasEtAl && s.hasIbid && s.score >= 3);
    assert.strictEqual(C.detectReferenceSignals("Plain prose.").score, 0);
    assert.deepStrictEqual(
      C.detectAcademicShorthand("See vol. 12, pp. 30-45, ed. Smith, https://x.example"),
      ["vol.", "pp.", "ed.", "URL"]
    );
  });
  check("citations: Nigerian signals + merge candidates", () => {
    const s = C.detectReferenceSignals("Per Adeyemi JSC in FCT/HC/CV/123/2024, see NWLR.");
    assert.ok(s.hasReporter && s.hasSuitNumber && s.hasPerJ, JSON.stringify(s));
    assert.ok(!C.detectReferenceSignals("Plain prose.").hasReporter);
    const mg = C.detectMergeCandidate(
      "The apex court held at length that no tribunal can divest itself of jurisdiction merely by declining to exercise it, a principle established early in Nigerian jurisprudence over many decades of appellate decisions across several judicial divisions. 5 See Smith (2021) on jurisdiction generally and Jones et al. for further commentary."
    );
    assert.ok(mg.suspect && mg.splitAt > 0, JSON.stringify(mg));
    const mg2 = C.detectMergeCandidate("1. See Smith (2021) on jurisdiction.");
    assert.strictEqual(mg2.suspect, false, "leading label is not embedded");
    const mg3 = C.detectMergeCandidate("In 1919 the committee met and resolved nothing.");
    assert.strictEqual(mg3.suspect, false, "years are not markers");
  });
}

// ─── matcher ───────────────────────────────────────────────────────────────
{
  const { buildMatchTable, excludeMarkersInBlocks, excludeNativeLeadingMarkers, EVIDENCE_MODEL } = load("footnotes/matcher.ts");
  assert.strictEqual(EVIDENCE_MODEL.version, "1.1");
  const mk = (n, pi) => ({ number: n, pattern: "bracketed", paragraphIndex: pi, contextBefore: "", contextAfter: "" });
  const blk = (n, pi, extra) => Object.assign({ number: n, text: "Note", paragraphIndex: pi }, extra);
  check("matcher: high default + repeat/conflict unchecked", () => {
    let m = buildMatchTable([mk(1, 1), mk(1, 2)], [blk(1, 10)], false, -1);
    assert.strictEqual(m[0].accepted, true);
    assert.strictEqual(m[1].accepted, false);
    assert.strictEqual(m[1].confidence, "medium");
    m = buildMatchTable([mk(2, 1)], [blk(2, false), blk(2, 11)], false, -1);
  });
  check("matcher: conflict pair surfaced", () => {
    const m = buildMatchTable([mk(2, 1)], [blk(2, 10), { number: 2, text: "Other", paragraphIndex: 11 }], false, -1);
    assert.strictEqual(m.length, 2);
    assert.strictEqual(m[0].accepted, false);
    assert.strictEqual(m[0].confidence, "medium");
    assert.strictEqual(m[1].accepted, false);
  });
  check("matcher: dense cap + low unchecked", () => {
    let m = buildMatchTable([mk(1, 1)], [blk(1, 10, { citationDense: true })], true, 5);
    assert.strictEqual(m[0].confidence, "medium");
    m = buildMatchTable([mk(1, 1)], [blk(1, 2)], true, 5);
    assert.strictEqual(m[0].confidence, "low");
    assert.strictEqual(m[0].accepted, false);
  });
  check("matcher: bibliography contradiction + boundary rule", () => {
    let m = buildMatchTable([mk(1, 1)], [blk(1, 10, { contradictions: ['bibliography: under "References" heading'] })], false, -1);
    assert.strictEqual(m[0].confidence, "medium");
    assert.ok(m[0].contradictions.some((c) => c.indexOf("bibliography") >= 0));
    m = buildMatchTable([mk(1, 1), mk(2, 2)], [blk(1, 10, { followedByLarge: true }), blk(2, 12, {})], false, -1);
    assert.strictEqual(m[0].confidence, "medium");
    m = buildMatchTable([mk(1, 1)], [blk(1, 10, { followedByLarge: true })], false, -1);
    assert.strictEqual(m[0].confidence, "high");
  });
  check("matcher: signals boost + evidence recorded", () => {
    const m = buildMatchTable([mk(3, 1)], [blk(3, 2, { referenceSignals: true })], true, 5);
    assert.strictEqual(m[0].confidence, "medium");
    assert.ok(m[0].pairingEvidence.length > 0);
  });
  check("matcher: gap decay + native exclusion", () => {
    const seq = [1, 2, 4, 5, 6, 7, 8, 9].map((n, i) => mk(n, i));
    const blks = [1, 2, 4, 5, 6, 7, 8, 9].map((n, i) => blk(n, 20 + i));
    let m = buildMatchTable(seq, blks, false, -1);
    assert.ok(m.every((x) => x.confidence === "high"), "gap of 1 in long run keeps high");
    const g3 = [1, 2, 8, 9].map((n, i) => mk(n, i));
    const gb = [1, 2, 8, 9].map((n, i) => blk(n, 20 + i));
    m = buildMatchTable(g3, gb, false, -1);
    assert.ok(m.every((x) => x.confidence !== "high"), "gap of 3+ forces review");
    assert.ok(m[0].contradictions.some((c) => c.indexOf("gap") >= 0));
    const sup = (n, pi) => ({ number: n, pattern: "superscript", paragraphIndex: pi, contextBefore: "", contextAfter: "" });
    const dup = [sup(1, 0), sup(1, 5), sup(2, 9)];
    const kept = excludeNativeLeadingMarkers(dup, 1);
    assert.deepStrictEqual(kept.map((x) => x.paragraphIndex), [5, 9], "native leading dropped");
    assert.strictEqual(excludeNativeLeadingMarkers(dup, 0).length, 3, "no exclusion without natives");
    assert.strictEqual(excludeNativeLeadingMarkers([sup(1, 0), sup(2, 9)], 1).length, 2, "no duplication, no drop");
  });
  check("matcher: markers inside note blocks are excluded", () => {
    const sup = (n, pi) => ({ number: n, pattern: "bracketed", paragraphIndex: pi, contextBefore: "", contextAfter: "" });
    const markers = [sup(4, 0), sup(4, 6), sup(5, 7), sup(5, 9)];
    const blocks = [
      { number: 4, text: "See British Yearbook", paragraphIndex: 6, span: 1 },
      { number: 5, text: "See American Journal", paragraphIndex: 7, span: 2 },
    ];
    const kept = excludeMarkersInBlocks(markers, blocks);
    assert.deepStrictEqual(kept.map((m) => m.paragraphIndex), [0, 9]);
  });
}

// ─── scanner pure helpers ──────────────────────────────────────────────────
{
  const S = load("footnotes/scanner.ts");
  check("scanner: superscript runs group only adjacent digits", () => {
    const text = "Treaty history1 shows early agreement12 and later text [4].";
    const hits = [
      { text: "1", superscript: true },
      { text: "1", superscript: true },
      { text: "2", superscript: true },
      { text: "4", superscript: false },
    ];
    const runs = S.groupSuperscriptDigits(hits, text);
    assert.deepStrictEqual(runs.map((r) => [r.number, r.index]), [[1, 14], [12, 37]]);
  });
  check("scanner: a single multi-digit hit stays one marker", () => {
    const text = "Agreement12 follows.";
    const runs = S.groupSuperscriptDigits([{ text: "12", superscript: true }], text);
    assert.deepStrictEqual(runs.map((r) => [r.number, r.index]), [[12, 9]]);
  });
  check("scanner: ordinary digits advance the cursor", () => {
    const text = "In 2021 the treaty was signed1.";
    const hits = [
      { text: "2021", superscript: false },
      { text: "1", superscript: true },
    ];
    const runs = S.groupSuperscriptDigits(hits, text);
    assert.deepStrictEqual(runs.map((r) => [r.number, r.index]), [[1, 29]]);
  });
  check("scanner: parenthetical years are not markers", () => {
    assert.strictEqual(S.isPlausibleParentheticalMarker(1), true);
    assert.strictEqual(S.isPlausibleParentheticalMarker(2021), false);
    assert.strictEqual(S.isPlausibleParentheticalMarker(1999), false);
  });
  check("scanner: loose block starters cover pasted-note forms", () => {
    const strict = S.blockStarters(false);
    const loose = S.blockStarters(true);
    const matches = (res, text) => res.some((re) => re.test(text));
    assert.strictEqual(matches(strict, "1 See Vienna Convention."), false);
    assert.strictEqual(matches(loose, "1 See Vienna Convention."), true);
    assert.strictEqual(matches(loose, "12 Continued note text."), true);
    assert.strictEqual(matches(loose, "(5) See American Journal."), true);
    assert.strictEqual(matches(strict, "[4] See British Yearbook."), true);
  });
  check("scanner: year-led law-report labels are not blocks", () => {
    assert.strictEqual(S.isYearLedCitationNumber(2020, "15 NWLR (Pt. 1721) 123"), true);
    assert.strictEqual(S.isYearLedCitationNumber(2020, "See Vienna Convention."), false);
    assert.strictEqual(S.isYearLedCitationNumber(9, "Orphan block with no marker."), false);
  });
  check("scanner: continuation merge is conservative", () => {
    assert.strictEqual(S.shouldMergeContinuation("12 Note text.", "still part of note twelve."), true);
    assert.strictEqual(S.shouldMergeContinuation("3. A complete citation. [FICTIONAL SOURCE]", "Expected match structure: reference 1."), false);
    assert.strictEqual(S.shouldMergeContinuation("A note ending in a colon:", "Capitalised continuation."), true);
    assert.strictEqual(S.shouldMergeContinuation("A note.", ""), false);
  });
}

// ─── note management helpers ───────────────────────────────────────────────
{
  const N = load("footnotes/notes.ts");
  check("notes: endnote numbering read from OOXML", () => {
    const xml =
      '<w:body><w:sectPr><w:endnotePr><w:numFmt w:val="lowerRoman"/><w:numStart w:val="3"/></w:endnotePr></w:sectPr></w:body>';
    assert.deepStrictEqual(N.endnoteNumberingFromOoxml(xml), { format: "lowerRoman", start: 3 });
    assert.deepStrictEqual(N.endnoteNumberingFromOoxml("<w:body/>"), { format: "decimal", start: 1 });
  });
  check("notes: endnote number formatting", () => {
    assert.strictEqual(N.formatEndnoteNumber(4, "decimal"), "4");
    assert.strictEqual(N.formatEndnoteNumber(4, "lowerRoman"), "iv");
    assert.strictEqual(N.formatEndnoteNumber(4, "upperRoman"), "IV");
    assert.strictEqual(N.formatEndnoteNumber(27, "lowerLetter"), "aa");
    assert.strictEqual(N.formatEndnoteNumber(2, "upperLetter"), "B");
  });
}

// ─── converter pure helpers ────────────────────────────────────────────────
{
  const { findBlockParagraphIndices, locateBlock, resolveMarkerParagraph, separatorForDeletion } = load("footnotes/converter.ts");
  check("converter: block spans delete fully", () => {
    const texts = ["Body", "1. First note", "continued note", "Body middle", "2. Second"];
    const idx = findBlockParagraphIndices(texts, [
      { number: 1, text: "First note continued note", paragraphIndex: 1, span: 2 },
      { number: 2, text: "Second", paragraphIndex: 4 },
    ]);
    assert.deepStrictEqual(idx, [4, 2, 1]);
  });
  check("converter: unlocated blocks reported, no silent keep", () => {
    const texts = ["Body", "1. First note", "Body middle"];
    // Edited since scan: starter text changed beyond recognition.
    assert.deepStrictEqual(locateBlock(texts, { number: 1, text: "Totally rewritten note", paragraphIndex: 1 }), []);
    // Merged-tail text alone never matches (starter content required).
    assert.deepStrictEqual(locateBlock(["Body", "continued note"], { number: 1, text: "First note continued note", paragraphIndex: 1, span: 2 }), []);
    // SpanKP: full span returned when starter matches.
    assert.deepStrictEqual(
      locateBlock(["Body", "1. First note", "continued note"], { number: 1, text: "First note continued note", paragraphIndex: 1, span: 2 }),
      [2, 1]
    );
  });
  check("converter: resolve by hint + context", () => {
    const texts = ["Ordinary 2024 figures here.", "Treaty history [1] shows agreement here."];
    const match = { marker: { number: 1, pattern: "bracketed", paragraphIndex: 5, contextBefore: "Treaty history ", contextAfter: " shows" }, block: { number: 1, text: "Note", paragraphIndex: 9 } };
    assert.strictEqual(resolveMarkerParagraph(texts, match), 1);
    const nomatch = { marker: { number: 9, pattern: "bracketed", paragraphIndex: 0, contextBefore: "zzz", contextAfter: "zzz" }, block: { number: 9, text: "N", paragraphIndex: 9 } };
    assert.strictEqual(resolveMarkerParagraph(texts, nomatch), -1);
  });
  check("converter: separator removed only when note area empties", () => {
    assert.strictEqual(separatorForDeletion(["Body", "-----", "1. Note", "2. Note", ""], [3, 2]), 1);
    assert.strictEqual(separatorForDeletion(["Body", "-----", "", "1. Note"], [3]), 1);
    // Unconverted note after the separator keeps the divider.
    assert.strictEqual(separatorForDeletion(["Body", "-----", "1. Note", "2. Note"], [2]), null);
    // A normal body paragraph above the blocks is never treated as separator.
    assert.strictEqual(separatorForDeletion(["Body", "1. Note"], [1]), null);
    assert.strictEqual(separatorForDeletion(["Body", "-----", "1. Note"], []), null);
  });
  const C = load("formatting/convert.ts");
  check("converter: paragraph boundaries merge into balanced runs", () => {
    const pkg = (body) =>
      '<pkg:package><pkg:part pkg:name="/word/document.xml"><pkg:xmlData>' +
      '<w:document xmlns:w="W"><w:body>' + body + "</w:body></w:document>" +
      "</pkg:xmlData></pkg:part></pkg:package>";
    const merged = C.mergeParagraphBoundaries(
      pkg(
        '<w:p w14:paraId="1"><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>one</w:t></w:r></w:p>' +
          '<w:p w14:paraId="2"><w:pPr><w:jc w:val="left"/></w:pPr><w:r><w:t>two</w:t></w:r></w:p>'
      )
    );
    assert.ok(merged.indexOf("<w:r><w:br/></w:r>") >= 0);
    assert.strictEqual((merged.match(/<w:p[ >]/g) || []).length, 1, "one paragraph");
    assert.strictEqual((merged.match(/<\/w:p>/g) || []).length, 1, "balanced close");
    assert.strictEqual((merged.match(/<w:pPr>/g) || []).length, 1, "second pPr dropped");
    assert.ok(merged.indexOf("<w:t>two</w:t>") >= 0, "text kept");
    // Word appends a self-closing paragraph for the final paragraph mark;
    // it is dropped instead of becoming a trailing blank line.
    const trailing = C.mergeParagraphBoundaries(
      pkg('<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p w14:paraId="3"/>')
    );
    assert.strictEqual((trailing.match(/<w:br\/>/g) || []).length, 0, "no trailing break");
    assert.strictEqual((trailing.match(/<\/w:p>/g) || []).length, 1, "balanced close");
    // An interior empty paragraph becomes a blank line (two breaks).
    const interior = C.mergeParagraphBoundaries(
      pkg('<w:p><w:r><w:t>one</w:t></w:r></w:p><w:p/><w:p><w:r><w:t>two</w:t></w:r></w:p>')
    );
    assert.strictEqual((interior.match(/<w:br\/>/g) || []).length, 2, "blank line kept");
    assert.strictEqual((interior.match(/<\/w:p>/g) || []).length, 1, "balanced close");
    assert.throws(
      () =>
        C.mergeParagraphBoundaries(
          pkg(
            '<w:p><w:pPr><w:sectPr/></w:pPr><w:r><w:t>one</w:t></w:r></w:p>' +
              '<w:p><w:r><w:t>two</w:t></w:r></w:p>'
          )
        ),
      /section break/,
      "section-crossing selection rejected"
    );
    assert.strictEqual(C.mergeParagraphBoundaries("<w:document/>"), null);
  });
}

// ─── numbering ─────────────────────────────────────────────────────────────
{
  const N = load("formatting/numbering.ts");
  check("numbering: converters", () => {
    assert.strictEqual(N.toAlpha(1), "a");
    assert.strictEqual(N.toAlpha(27), "aa");
    assert.strictEqual(N.toRoman(4), "iv");
    assert.strictEqual(N.toRoman(2026), "mmxxvi");
  });
  check("numbering: gap/dup repair + rerun stability", () => {
    const items = [1, 2, 2, 4].map((n, i) => ({ paragraphIndex: i, kind: "manual", prefix: n + ".", level: 1 }));
    const plan = N.previewRepair(
      [{ paragraphIndex: 2, issue: "duplicate", detail: "" }, { paragraphIndex: 3, issue: "gap", detail: "" }],
      items
    );
    assert.deepStrictEqual(plan.edits[0], { paragraphIndex: 2, before: "2.", after: "3." });
    assert.deepStrictEqual(plan.edits[1], { paragraphIndex: 3, before: "4.", after: "4." });
  });
  check("numbering: manual runs segment at non-manual paragraphs", () => {
    const items = [
      { paragraphIndex: 0, kind: "manual", prefix: "1.", level: 1 },
      { paragraphIndex: 1, kind: "manual", prefix: "2.", level: 1 },
      { paragraphIndex: 2, kind: "plain", text: "" },
      { paragraphIndex: 3, kind: "manual", prefix: "3.", level: 1 },
      { paragraphIndex: 4, kind: "plain", text: "Body prose ends the run." },
      { paragraphIndex: 5, kind: "manual", prefix: "1.", level: 1 },
      { paragraphIndex: 6, kind: "manual", prefix: "2.", level: 1 },
    ];
    const segments = N.manualSegmentMap(items);
    assert.strictEqual(segments.get(0), segments.get(1));
    assert.strictEqual(segments.get(1), segments.get(3));
    assert.notStrictEqual(segments.get(3), segments.get(5));
    assert.strictEqual(segments.get(5), segments.get(6));
  });
  check("numbering: repair never crosses a segment boundary", () => {
    const items = [
      { paragraphIndex: 0, kind: "manual", prefix: "1.", level: 1 },
      { paragraphIndex: 1, kind: "manual", prefix: "2.", level: 1 },
      { paragraphIndex: 2, kind: "plain", text: "Separate block follows." },
      { paragraphIndex: 3, kind: "manual", prefix: "1.", level: 1 },
    ];
    const plan = N.previewRepair(
      [{ paragraphIndex: 3, issue: "duplicate", detail: "" }],
      items
    );
    assert.deepStrictEqual(plan.edits[0], { paragraphIndex: 3, before: "1.", after: "1." });
  });
  check("numbering: roman token inside alpha run is a style change", () => {
    const items = [
      { paragraphIndex: 0, kind: "manual", prefix: "(a)", level: 2 },
      { paragraphIndex: 1, kind: "manual", prefix: "(b)", level: 2 },
      { paragraphIndex: 2, kind: "manual", prefix: "(iv)", level: 2 },
    ];
    const cls = N.classifyManualSequence(items);
    assert.strictEqual(cls.get(0).style, "alpha");
    assert.strictEqual(cls.get(1).style, "alpha");
    assert.strictEqual(cls.get(2).style, "roman");
  });
  check("numbering: (c) is alpha, restart untouched", () => {
    const items = [
      { paragraphIndex: 0, kind: "manual", prefix: "(a)", level: 2 },
      { paragraphIndex: 1, kind: "manual", prefix: "(c)", level: 2 },
      { paragraphIndex: 2, kind: "manual", prefix: "1.", level: 1 },
    ];
    const plan = N.previewRepair(
      [{ paragraphIndex: 1, issue: "gap", detail: "" }, { paragraphIndex: 2, issue: "restart", detail: "" }],
      items
    );
    assert.strictEqual(plan.edits.length, 1);
    assert.deepStrictEqual(plan.edits[0], { paragraphIndex: 1, before: "(c)", after: "(b)" });
  });
}

// ─── profiles ──────────────────────────────────────────────────────────────
{
  const P = load("formatting/profiles.ts");
  check("profiles: validation matrix", () => {
    const good = { schemaVersion: 1, id: "x", name: "X", font: { bold: true, size: 12 } };
    assert.ok(P.validateProfile(good).data);
    assert.ok(P.validateProfile({ schemaVersion: 1, id: "x", name: "X" }).data);
    assert.ok(P.validateProfile({ schemaVersion: 2, id: "x", name: "X" }).error.indexOf("schemaVersion") >= 0);
    assert.ok(P.validateProfile({ schemaVersion: 1, id: "x", name: "X", bogus: 1 }).error.indexOf("bogus") >= 0);
    assert.ok(P.validateProfile({ schemaVersion: 1, id: "x", name: "X", font: { underline: "squiggle" } }).error);
    assert.ok(P.validateProfile("nope").error);
    assert.ok(P.importProfile("{bad").error.indexOf("JSON") >= 0);
  });
  check("profiles: round-trip + builtins", () => {
    const good = { schemaVersion: 1, id: "x", name: "X" };
    assert.strictEqual(P.importProfile(P.exportProfile(good)).data.id, "x");
    assert.throws(() => P.exportProfile({ schemaVersion: 1 }));
    for (const b of P.BUILTIN_PROFILES) {
      assert.ok(P.validateProfile(b).data, "builtin " + b.id);
    }
  });
}

// ─── cleanup OOXML helpers ────────────────────────────────────────────────
{
  const R = load("formatting/removal.ts");
  check("cleanup: break matching tolerates OOXML attribute order", () => {
    const xml = '<w:p><w:br w:clear="all" w:type="page"/><w:br w:type="column"></w:br><w:br w:type="text"/></w:p>';
    const page = R.stripBreaks(xml, "page");
    const column = R.stripBreaks(page.xml, "column");
    assert.strictEqual(page.count, 1);
    assert.strictEqual(column.count, 1);
    assert.ok(column.xml.indexOf('w:type="text"') >= 0);
  });
  check("cleanup: hidden runs respect vanish=false", () => {
    const xml = '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>secret</w:t></w:r><w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>shown</w:t></w:r></w:p>';
    const result = R.stripHiddenRuns(xml);
    assert.strictEqual(result.count, 1);
    assert.ok(result.xml.indexOf("secret") < 0);
    assert.ok(result.xml.indexOf("shown") >= 0);
  });
  check("cleanup: text boxes remove pict/drawing containers", () => {
    const xml = '<w:p><w:pict><v:shape><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></v:shape></w:pict><w:r><w:t>keep</w:t></w:r></w:p>';
    const result = R.stripTextBoxContainers(xml);
    assert.strictEqual(result.count, 1);
    assert.ok(result.xml.indexOf("box") < 0);
    assert.ok(result.xml.indexOf("keep") >= 0);
  });
  check("cleanup: tabs become spaces without touching tab stops", () => {
    const xml = '<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:tab/><w:t>A</w:t></w:r></w:p>';
    const result = R.tabsToSpacesInOoxml(xml);
    assert.strictEqual(result.count, 1);
    assert.ok(result.xml.indexOf('w:pos="720"') >= 0, "tab stop kept");
    assert.ok(result.xml.indexOf("<w:tab/>") < 0, "in-run tab replaced");
    assert.ok(result.xml.indexOf("<w:b/>") >= 0, "run formatting kept");
    assert.ok(result.xml.indexOf('<w:t xml:space="preserve"> </w:t>') >= 0, "space inserted");
  });
  check("cleanup: repeated manual line breaks collapse", () => {
    const two = R.collapseManualLineBreaksInOoxml('<w:p><w:r><w:t>a</w:t><w:br/><w:br/><w:t>b</w:t></w:r></w:p>');
    assert.strictEqual(two.count, 1);
    assert.strictEqual((two.xml.match(/<w:br\/>/g) || []).length, 1);
    const three = R.collapseManualLineBreaksInOoxml('<w:p><w:br/><w:r><w:br/></w:r><w:br/></w:p>');
    assert.strictEqual(three.count, 2);
    assert.strictEqual((three.xml.match(/<w:br\/>/g) || []).length, 1);
    const spaced = R.collapseManualLineBreaksInOoxml('<w:p><w:br/><w:r><w:t> </w:t></w:r><w:br/></w:p>');
    assert.strictEqual(spaced.count, 1);
    const content = R.collapseManualLineBreaksInOoxml('<w:p><w:br/><w:r><w:t>x</w:t></w:r><w:br/></w:p>');
    assert.strictEqual(content.count, 0, "visible text blocks collapse");
    const page = R.collapseManualLineBreaksInOoxml('<w:p><w:br/><w:br w:type="page"/></w:p>');
    assert.strictEqual(page.count, 0, "page break is not a manual break");
  });
  check("cleanup: drop caps and frames are separated", () => {
    const xml = '<w:p><w:pPr><w:framePr w:dropCap="drop" w:lines="3"/><w:framePr w:x="10"/></w:pPr></w:p>';
    const drop = R.stripDropCaps(xml);
    assert.strictEqual(drop.count, 1);
    assert.ok(drop.xml.indexOf("w:dropCap") < 0);
    assert.ok(drop.xml.indexOf('<w:framePr w:x="10"/>') >= 0, "plain frame kept");
    const frames = R.stripFrames(xml);
    assert.strictEqual(frames.count, 1);
    assert.ok(frames.xml.indexOf("w:dropCap") >= 0, "drop cap kept");
    assert.ok(frames.xml.indexOf('<w:framePr w:x="10"/>') < 0, "frame removed");
  });
  check("cleanup: horizontal rule detection", () => {
    const border = '<w:p><w:pPr><w:pBdr><w:bottom w:val="single"/></w:pBdr></w:pPr></w:p>';
    assert.ok(R.isHorizontalRuleParagraph("---", "<w:p/>"));
    assert.ok(R.isHorizontalRuleParagraph("", border));
    assert.ok(!R.isHorizontalRuleParagraph("Heading", border), "bordered heading kept");
    assert.ok(!R.isHorizontalRuleParagraph("", "<w:p/>"));
  });
  check("cleanup: body package transform handles tables and nested paragraphs", () => {
    const body =
      '<w:body><w:p><w:r><w:t>one</w:t></w:r></w:p>' +
      '<w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
      '<w:p><w:r><w:drawing><w:txbxContent><w:p><w:r><w:t>box</w:t></w:r></w:p></w:txbxContent></w:drawing></w:r></w:p>' +
      "</w:body>";
    const pkg =
      '<pkg:package><pkg:part pkg:name="/word/document.xml"><pkg:xmlData>' +
      '<w:document xmlns:w="W">' + body + "</w:document>" +
      "</pkg:xmlData></pkg:part></pkg:package>";
    const transform = (fragment) => {
      const hits = (fragment.match(/<w:t>/g) || []).length;
      return {
        xml: fragment.replace(/<w:t>([^<]*)<\/w:t>/g, (_, text) => "<w:t>" + text.toUpperCase() + "</w:t>"),
        count: hits,
      };
    };
    const result = R.transformBodyPackage(pkg, transform);
    assert.strictEqual(result.count, 3);
    assert.ok(result.xml.indexOf("<w:t>ONE</w:t>") >= 0);
    assert.ok(result.xml.indexOf("<w:t>CELL</w:t>") >= 0);
    assert.ok(result.xml.indexOf("<w:t>BOX</w:t>") >= 0);
    const opens = (result.xml.match(/<w:p[\s>]/g) || []).length;
    const closes = (result.xml.match(/<\/w:p>/g) || []).length;
    assert.strictEqual(opens, closes, "paragraphs stay balanced");
    assert.strictEqual(R.transformBodyPackage(pkg, () => ({ xml: "", count: 0 })).xml, pkg, "no-op returns package");
  });
}

// ─── text helpers ──────────────────────────────────────────────────────────
{
  const T = load("formatting/text.ts");
  check("text: ordinal splits preserve runs", () => {
    const xml = '<w:p><w:pPr/><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">The 1st and 22nd</w:t></w:r></w:p>';
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.changed, 2);
    assert.ok(r.xml.indexOf("<w:b/>") >= 0, "bold kept");
    assert.ok(r.xml.indexOf(" and 22</w:t>") >= 0, "middle text normal");
    const opens = (r.xml.match(/<w:r[\s>]/g) || []).length;
    const closes = (r.xml.match(/<\/w:r>/g) || []).length;
    assert.strictEqual(opens, closes, "balanced runs");
  });
  check("text: ordinal split preserves spaces without xml:space", () => {
    const xml = '<w:p><w:r><w:t>1st  2nd  3rd</w:t></w:r></w:p>';
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.changed, 3);
    assert.ok(/<w:t xml:space="preserve">  2/.test(r.xml), "space kept: " + r.xml);
    const flat = r.xml.replace(/<[^>]+>/g, "");
    assert.strictEqual(flat, "1st  2nd  3rd");
  });
  check("text: ordinal helper follows English suffix rules", () => {
    const cases = [
      [1, "st"], [2, "nd"], [3, "rd"], [4, "th"], [10, "th"],
      [11, "th"], [12, "th"], [13, "th"], [21, "st"], [22, "nd"],
      [23, "rd"], [101, "st"], [111, "th"], [112, "th"], [113, "th"],
    ];
    for (const [n, suffix] of cases) {
      assert.strictEqual(T.ordinalSuffix(n), suffix, String(n));
    }
  });
  check("text: malformed ordinal suffixes are corrected", () => {
    const xml = '<w:p><w:r><w:t>1rd 2st 3th 11st 12nd 13rd 21th 22nd 23rd</w:t></w:r></w:p>';
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.found, 9);
    assert.strictEqual(r.changed, 9);
    assert.strictEqual(r.corrected, 7);
    assert.strictEqual(r.xml.replace(/<[^>]+>/g, ""), "1st 2nd 3rd 11th 12th 13th 21st 22nd 23rd");
    assert.strictEqual(
      (r.xml.match(/<w:vertAlign w:val="superscript"\/>/g) || []).length,
      9,
      "one superscript run per ordinal"
    );
  });
  check("text: superscript malformed suffixes are repaired in place", () => {
    const xml =
      '<w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>' +
      "<w:t>1rd and 12nd and 3rd</w:t></w:r></w:p>";
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.found, 3);
    assert.strictEqual(r.changed, 0);
    assert.strictEqual(r.corrected, 2);
    assert.strictEqual(r.fixedInPlace, 2);
    assert.strictEqual((r.xml.match(/<w:r[\s>]/g) || []).length, 1, "no split");
    assert.strictEqual(r.xml.replace(/<[^>]+>/g, ""), "1st and 12th and 3rd");
  });
  check("text: superscript suffix runs are corrected across runs", () => {
    const xml =
      '<w:p><w:r><w:t xml:space="preserve">1</w:t></w:r>' +
      '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>rd</w:t></w:r>' +
      '<w:r><w:t xml:space="preserve"> and 12</w:t></w:r>' +
      '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>nd</w:t></w:r></w:p>';
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.found, 2);
    assert.strictEqual(r.changed, 0);
    assert.strictEqual(r.corrected, 2);
    assert.strictEqual(r.fixedInPlace, 2);
    assert.ok(r.xml.indexOf("<w:t>st</w:t>") >= 0, "1rd became 1st");
    assert.ok(r.xml.indexOf("<w:t>th</w:t>") >= 0, "12nd became 12th");
    assert.strictEqual(r.xml.replace(/<[^>]+>/g, ""), "1st and 12th");
  });
  check("text: split number chooses suffix from the full number", () => {
    const xml =
      '<w:p><w:r><w:t>1</w:t></w:r><w:r><w:t>2</w:t></w:r>' +
      '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>nd</w:t></w:r></w:p>';
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.corrected, 1);
    assert.strictEqual(r.xml.replace(/<[^>]+>/g, ""), "12th");
  });
  check("text: correct superscript suffix runs stay untouched across runs", () => {
    const xml =
      '<w:p><w:r><w:t>1</w:t></w:r><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>' +
      "<w:t>st</w:t></w:r></w:p>";
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.found, 1);
    assert.strictEqual(r.corrected, 0);
    assert.strictEqual(r.xml, xml);
  });
  check("text: non-superscript cross-run ordinal is left untouched", () => {
    const xml = '<w:p><w:r><w:t>1</w:t></w:r><w:r><w:t>st</w:t></w:r></w:p>';
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.found, 0);
    assert.strictEqual(r.changed, 0);
    assert.strictEqual(r.corrected, 0);
    assert.strictEqual(r.xml, xml);
  });
  check("text: suffix repair never crosses a paragraph boundary", () => {
    const xml =
      '<w:p><w:r><w:t>1</w:t></w:r></w:p>' +
      '<w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:t>st</w:t></w:r></w:p>';
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.found, 0);
    assert.strictEqual(r.corrected, 0);
    assert.strictEqual(r.xml, xml);
  });
  check("text: correct superscript ordinals stay untouched", () => {
    const xml =
      '<w:p><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>' +
      "<w:t>1st and 2nd</w:t></w:r></w:p>";
    const r = T.superscriptOrdinalsInOoxml(xml);
    assert.strictEqual(r.found, 2);
    assert.strictEqual(r.changed, 0);
    assert.strictEqual(r.corrected, 0);
    assert.strictEqual(r.xml, xml);
  });
  check("text: paragraph fragment extraction", () => {
    const pkg =
      '<?xml version="1.0"?><pkg:package xmlns:pkg="P">' +
      '<pkg:part pkg:name="/word/document.xml"><pkg:xmlData>' +
      '<w:document xmlns:w="W" xmlns:w14="W14"><w:body>' +
      '<w:p w14:paraId="1"><w:r><w:t>Hello</w:t></w:r></w:p>' +
      '<w:sectPr/></w:body></w:document>' +
      "</pkg:xmlData></pkg:part>" +
      '<pkg:part pkg:name="/word/footnotes.xml"><pkg:xmlData>' +
      '<w:footnotes xmlns:w="W"><w:footnote><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote></w:footnotes>' +
      "</pkg:xmlData></pkg:part></pkg:package>";
    const frag = T.extractParagraphFragment(pkg);
    assert.ok(frag.startsWith("<w:p "), "fragment starts at paragraph: " + frag);
    assert.ok(frag.indexOf('xmlns:w="W"') >= 0, "w namespace copied");
    assert.ok(frag.indexOf('xmlns:w14="W14"') >= 0, "w14 namespace copied");
    assert.ok(frag.indexOf("<w:t>Hello</w:t>") >= 0, "paragraph text kept");
    assert.ok(frag.indexOf("note") < 0, "other parts excluded");
    assert.ok(frag.indexOf("sectPr") < 0, "section properties excluded");
    assert.ok(frag.endsWith("</w:p>"), "fragment ends at paragraph");
    const rebuilt = T.replaceBodyParagraph(pkg, frag);
    assert.ok(rebuilt.indexOf("<w:t>Hello</w:t>") >= 0, "paragraph kept in package");
    assert.ok(rebuilt.indexOf("note") >= 0, "other parts kept");
    assert.ok(rebuilt.indexOf("<w:sectPr/>") >= 0, "section properties kept");
    assert.strictEqual((rebuilt.match(/<w:t>Hello<\/w:t>/g) || []).length, 1, "no duplicate paragraph");
    const empty = T.extractParagraphFragment(
      '<pkg:package><pkg:part pkg:name="/word/document.xml"><pkg:xmlData>' +
        '<w:document xmlns:w="W"><w:body><w:p/></w:body></w:document>' +
        "</pkg:xmlData></pkg:part></pkg:package>"
    );
    assert.strictEqual(empty, '<w:p xmlns:w="W"/>');
  });
  check("text: rewrite preserves formatting", () => {
    const xml = '<w:p><w:pPr/><w:r><w:rPr><w:b/></w:rPr><w:t>Bold lead</w:t></w:r><w:r><w:t> and plain tail</w:t></w:r></w:p>';
    const out = T.rewriteTextPreservingRuns(xml, "Bold lead and plain tail", "BOLD LEAD AND PLAIN TAIL");
    assert.ok(out && out.indexOf("<w:b/>") >= 0, "bold kept");
    assert.ok(out.indexOf(">BOLD LEAD</w:t>") >= 0, "mapped into bold run");
    const xml2 = '<w:p><w:pPr/><w:r><w:rPr><w:i/></w:rPr><w:t>a   </w:t></w:r><w:r><w:t>b</w:t></w:r></w:p>';
    const out2 = T.rewriteTextPreservingRuns(xml2, "a   b", "a b");
    assert.ok(out2 && out2.indexOf("a </w:t>") >= 0, "collapse exact: " + out2);
    const out3 = T.rewriteTextPreservingRuns(xml2, "a   b\r", "a b\r");
    assert.ok(out3 && out3.indexOf("a </w:t>") >= 0 && out3.indexOf("\r") === -1, "paragraph mark stripped: " + out3);
    assert.strictEqual(T.rewriteTextPreservingRuns(xml, "different", "DIFFERENT"), null, "mismatch null");
  });
}

// ─── ribbon feedback ──────────────────────────────────────────────────────
{
  const F = load("shared/feedback.ts");
  check("feedback: normalizes result shapes", () => {
    assert.deepStrictEqual(F.readActionStats(4), { changed: 4 });
    assert.deepStrictEqual(F.readActionStats({ data: 3 }), { changed: 3 });
    assert.deepStrictEqual(F.readActionStats({ data: { changed: 2, skipped: 1 } }), {
      changed: 2,
      skipped: 1,
    });
    assert.deepStrictEqual(
      F.readActionStats({ found: 9, changed: 9, skipped: 2, corrected: 7, pages: "2–4" }),
      { found: 9, changed: 9, skipped: 2, corrected: 7, pages: "2–4" }
    );
    assert.strictEqual(F.readActionStats({ error: "boom" }), null);
    assert.strictEqual(F.readActionStats(null), null);
    assert.strictEqual(F.readActionStats("4"), null);
  });
  check("feedback: messages report found, changed, skipped, corrected, and pages", () => {
    assert.strictEqual(
      F.feedbackMessage({ found: 9, changed: 9, corrected: 7, pages: "2–4" }),
      "9 found; 9 changed. 7 invalid ordinal suffixes corrected. Pages 2–4."
    );
    assert.strictEqual(F.feedbackMessage({ found: 4, changed: 0, skipped: 4 }), "4 found; 0 changed. 4 skipped.");
    assert.strictEqual(F.feedbackMessage({ found: 0 }), "No matching content found.");
    assert.strictEqual(F.feedbackMessage({ changed: 5 }), "5 changes applied.");
    assert.strictEqual(F.feedbackMessage({ changed: 3, pages: "7" }), "3 changes applied. Pages 7.");
    assert.strictEqual(F.feedbackMessage(null), "Finished.");
  });
}

console.log(`\nAll ${passed} suites passed.`);
