/**
 * text.ts — text cleanup engine. Case conversion and trims removed as
 * native-duplicate (Word Change Case + Find/Replace cover them one-to-one).
 * Kept: collapse (no native one-click), ordinals (no native retroactive op).
 *
 * Stress-test lesson: Range.insertText(Replace) regenerates runs and WIPES
 * direct character formatting on the rewritten span (same data-loss class as
 * KuTools' .Text assignment). Every function here instead rewrites <w:t>
 * contents inside the paragraph OOXML, preserving all <w:rPr> formatting.
 */
import { safeWordRun } from "../shared/wordUtils";

/**
 * Paragraph.getOoxml() returns a flat OPC package whose /word/document.xml part
 * contains exactly the requested paragraph. Inserting the whole ~380 KB package
 * for every paragraph is slow and eventually trips Word's staleness checks.
 * Extract just the <w:p> fragment and make it self-contained by copying the
 * document element's namespace declarations onto it.
 */
export function extractParagraphFragment(xml: string): string | null {
  const docPart = Math.max(
    xml.indexOf('pkg:name="/word/document.xml"'),
    xml.indexOf("pkg:name='/word/document.xml'")
  );
  let searchFrom = 0;
  if (docPart >= 0) {
    searchFrom = xml.indexOf("<w:body", docPart);
    if (searchFrom < 0) return null;
  }
  const pRe = /<w:p(?=[\s/>])/g;
  pRe.lastIndex = searchFrom;
  const pMatch = pRe.exec(xml);
  if (!pMatch) return null;
  const start = pMatch.index;
  const openEnd = xml.indexOf(">", start);
  if (openEnd < 0) return null;
  let end: number;
  if (xml.charAt(openEnd - 1) === "/") {
    end = openEnd + 1;
  } else {
    const close = xml.indexOf("</w:p>", openEnd);
    if (close < 0) return null;
    end = close + 6;
  }
  let fragment = xml.slice(start, end);

  if (docPart >= 0) {
    const docOpen = xml.lastIndexOf("<w:document", searchFrom);
    if (docOpen >= 0) {
      const docTagEnd = xml.indexOf(">", docOpen);
      const docTag = xml.slice(docOpen, docTagEnd + 1);
      const existing = new Set(
        (fragment.match(/xmlns(?::[A-Za-z0-9_.-]+)?=/g) ?? []).map((a) => a.slice(0, -1))
      );
      const missing: string[] = [];
      const nsRe = /xmlns(?::[A-Za-z0-9_.-]+)?="[^"]*"/g;
      let ns: RegExpExecArray | null;
      while ((ns = nsRe.exec(docTag)) !== null) {
        const name = ns[0].slice(0, ns[0].indexOf("="));
        if (!existing.has(name)) missing.push(ns[0]);
      }
      if (missing.length > 0) {
        const at = xml.charAt(openEnd - 1) === "/" ? openEnd - 1 - start : openEnd - start;
        fragment = `${fragment.slice(0, at)} ${missing.join(" ")}${fragment.slice(at)}`;
      }
    }
  }
  return fragment;
}

/** Replace the first <w:p> in the package's document body with `fragment`. */
export function replaceBodyParagraph(packageXml: string, fragment: string): string | null {
  const docPart = Math.max(
    packageXml.indexOf('pkg:name="/word/document.xml"'),
    packageXml.indexOf("pkg:name='/word/document.xml'")
  );
  const body = packageXml.indexOf("<w:body", docPart >= 0 ? docPart : 0);
  if (body < 0) return null;
  const pRe = /<w:p(?=[\s/>])/g;
  pRe.lastIndex = body;
  const pMatch = pRe.exec(packageXml);
  if (!pMatch) return null;
  const start = pMatch.index;
  const openEnd = packageXml.indexOf(">", start);
  if (openEnd < 0) return null;
  let end: number;
  if (packageXml.charAt(openEnd - 1) === "/") {
    end = openEnd + 1;
  } else {
    const close = packageXml.indexOf("</w:p>", openEnd);
    if (close < 0) return null;
    end = close + 6;
  }
  return packageXml.slice(0, start) + fragment + packageXml.slice(end);
}

export interface ParagraphPatch {
  index: number;
  /** Self-contained <w:p> fragment, or null to fall back to plain text. */
  xml: string | null;
  next: string;
  text: string;
}

/**
 * Apply paragraph patches in small batches, re-acquiring the paragraph
 * collection before each batch (OOXML inserts bump the document revision and
 * stale paragraph proxies fail with "data is not current"). A failed batch is
 * retried one paragraph at a time so one bad paragraph cannot block the rest.
 */
export async function applyParagraphPatches(
  context: Word.RequestContext,
  scope: "selection" | "document",
  patches: ParagraphPatch[]
): Promise<{ index: number; error: string }[]> {
  const failed: { index: number; error: string }[] = [];
  const acquire = (): Word.ParagraphCollection =>
    scope === "selection"
      ? context.document.getSelection().paragraphs
      : context.document.body.paragraphs;
  const BATCH = 10;
  const applyOne = (para: Word.Paragraph, patch: ParagraphPatch): void => {
    if (patch.xml !== null) {
      para.insertOoxml(patch.xml, Word.InsertLocation.replace);
    } else {
      // Round-trip mismatch (e.g. field codes inside runs): legacy path.
      para.insertText(patch.next, Word.InsertLocation.replace);
    }
  };
  for (let start = 0; start < patches.length; start += BATCH) {
    const batch = patches.slice(start, start + BATCH);
    try {
      const fresh = acquire();
      fresh.load("text");
      await context.sync();
      for (const patch of batch) {
        applyOne(fresh.items[patch.index], patch);
      }
      await context.sync();
    } catch {
      for (const patch of batch) {
        try {
          const fresh = acquire();
          fresh.load("text");
          await context.sync();
          applyOne(fresh.items[patch.index], patch);
          await context.sync();
        } catch (err) {
          failed.push({
            index: patch.index,
            error: err instanceof Error ? err.message : String(err),
          });
        }
      }
    }
  }
  return failed;
}

export async function collapseMultipleSpaces(): Promise<{
  data?: { found: number; changed: number; pages?: string };
  error?: string;
}> {
  return safeWordRun(async (context) => {
    const selection = context.document.getSelection();
    selection.load("text");
    return rewriteSelectionText(context, selection, (text) => {
      const next = text.replace(/ {2,}/g, " ");
      return next === text ? null : next;
    });
  });
}

function decodeXmlEntities(text: string): string {
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

function encodeXmlEntities(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

/**
 * Rewrite a paragraph's text inside its OOXML, distributing the new text
 * across the existing <w:t> runs so every character keeps its run formatting.
 * Alignment is positional for equal-length transforms (case changes) and
 * deletion-aware for shortening transforms (trim/collapse): kept characters
 * map back to their original runs exactly. Returns null when the OOXML text
 * does not round-trip (caller falls back to plain insertText).
 */
export function rewriteTextPreservingRuns(
  xml: string,
  oldText: string,
  newText: string
): string | null {
  interface Seg {
    start: number;
    end: number;
    attrs: string;
    text: string;
  }
  const segs: Seg[] = [];
  const re = /<w:t([^>]*)>([^<]*)<\/w:t>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) !== null) {
    segs.push({ start: m.index, end: m.index + m[0].length, attrs: m[1], text: decodeXmlEntities(m[2]) });
  }
  const flat = segs.map((s) => s.text).join("");
  // Word's Paragraph.text appends the paragraph mark ("\r"), which is not part
  // of any <w:t>; strip it from both sides or the CR is injected into the XML
  // and insertOoxml rejects the whole paragraph.
  const stripParagraphMark = (text: string): string =>
    text.endsWith("\r") ? text.substring(0, text.length - 1) : text;
  const source = stripParagraphMark(oldText);
  const target = stripParagraphMark(newText);
  if (flat !== source) {
    return null;
  }
  // Map each new-text char to the run that owned its source char.
  const runOfChar: number[] = [];
  segs.forEach((seg, runIdx) => {
    for (let k = 0; k < seg.text.length; k++) {
      runOfChar.push(runIdx);
    }
  });
  const owners: number[] = [];
  if (target.length === flat.length) {
    // Positional (case changes): char i keeps run i's formatting exactly.
    for (let i = 0; i < target.length; i++) {
      owners.push(runOfChar[i]);
    }
  } else {
    // Deletion-aware (trim/collapse): kept characters map back exactly;
    // insertions (e.g. ß → SS) inherit the current run.
    let oi = 0;
    let ni = 0;
    while (ni < target.length && oi < flat.length) {
      if (flat[oi] === target[ni]) {
        owners.push(runOfChar[oi]);
        oi++;
        ni++;
      } else if (target.length > flat.length) {
        owners.push(runOfChar[Math.min(oi, runOfChar.length - 1)]);
        ni++;
      } else {
        oi++;
      }
    }
    while (ni < target.length) {
      owners.push(runOfChar.length > 0 ? runOfChar[runOfChar.length - 1] : 0);
      ni++;
    }
  }
  if (owners.length !== target.length) {
    return null;
  }
  const perRun: string[] = segs.map(() => "");
  target.split("").forEach((ch, idx) => {
    perRun[owners[idx]] += ch;
  });
  let out = "";
  let cursor = 0;
  segs.forEach((seg, idx) => {
    out += xml.substring(cursor, seg.start);
    out += `<w:t${seg.attrs}>${encodeXmlEntities(perRun[idx])}</w:t>`;
    cursor = seg.end;
  });
  out += xml.substring(cursor);
  return out;
}

async function rewriteSelectionText(
  context: Word.RequestContext,
  selection: Word.Range,
  transform: (text: string) => string | null
): Promise<{ found: number; changed: number; pages?: string }> {
  const paragraphs = selection.paragraphs;
  paragraphs.load("items/text");
  await context.sync();
  if (selection.text.trim().length === 0 || paragraphs.items.length === 0) {
    throw new Error("No text selected. Select text before applying this operation.");
  }

  // Only pull OOXML for paragraphs that actually change. Requesting the
  // whole document's XML in one batch can exceed Word's payload limit
  // (GeneralException) and is wasted work for untouched paragraphs.
  const candidates: { index: number; text: string; next: string }[] = [];
  for (let i = 0; i < paragraphs.items.length; i++) {
    const text = paragraphs.items[i].text;
    const next = transform(text);
    if (next !== null) {
      candidates.push({ index: i, text, next });
    }
  }
  if (candidates.length === 0) {
    return { found: 0, changed: 0 };
  }
  const ooxmls = candidates.map((c) => paragraphs.items[c.index].getOoxml());
  await context.sync();

  const patches: ParagraphPatch[] = [];
  for (let k = 0; k < candidates.length; k++) {
    const { index, text, next } = candidates[k];
    // Patch only the requested paragraph fragment, then splice it back into
    // the package. Patching the raw package would also touch <w:t> nodes in
    // footnotes/styles, and inserting a bare fragment is rejected by Word.
    const pkg = ooxmls[k].value;
    const fragment = extractParagraphFragment(pkg);
    const patched = fragment === null ? null : rewriteTextPreservingRuns(fragment, text, next);
    const xml = patched === null ? null : replaceBodyParagraph(pkg, patched);
    patches.push({ index, xml, next, text });
  }
  const failed = await applyParagraphPatches(context, "selection", patches);
  if (failed.length > 0) {
    const details = failed.map((f) => {
      const patch = patches.find((p) => p.index === f.index);
      return `#${f.index} ${f.error} :: ${patch ? patch.text.slice(0, 60) : ""}`;
    });
    throw new Error(`Collapse failed for ${failed.length} paragraph(s): ${details.join(" | ")}`);
  }
  const changedIndexes = candidates.map((c) => c.index);
  const pages = await pageSpanFor(context, paragraphs, changedIndexes);
  await flashChangedParagraphs(context, selection, paragraphs, changedIndexes);
  return { found: candidates.length, changed: changedIndexes.length, pages };
}

/** English ordinal suffix for a cardinal number (1st, 2nd, 3rd, 4th …). */
export type OrdinalSuffix = "st" | "nd" | "rd" | "th";

export function ordinalSuffix(value: number): OrdinalSuffix {
  const n = Math.abs(Math.trunc(value));
  const mod100 = n % 100;
  if (mod100 >= 11 && mod100 <= 13) {
    return "th";
  }
  switch (n % 10) {
    case 1:
      return "st";
    case 2:
      return "nd";
    case 3:
      return "rd";
    default:
      return "th";
  }
}

/**
 * Page span (e.g. "2–5") for the first and last changed paragraphs. Page
 * numbers come from Word's layout, not from the OOXML, so this is best-effort:
 * any host that does not expose Range.pages simply omits the span.
 */
async function pageSpanFor(
  context: Word.RequestContext,
  paragraphs: Word.ParagraphCollection,
  indexes: number[]
): Promise<string | undefined> {
  if (indexes.length === 0) {
    return undefined;
  }
  try {
    const ordered = [...indexes].sort((a, b) => a - b);
    const first = paragraphs.items[ordered[0]].getRange().pages;
    const last = paragraphs.items[ordered[ordered.length - 1]].getRange().pages;
    first.load("items");
    last.load("items");
    await context.sync();
    const numbers = [...first.items, ...last.items]
      .map((page) => page.index)
      .filter((index) => typeof index === "number");
    if (numbers.length === 0) {
      return undefined;
    }
    const min = Math.min(...numbers);
    const max = Math.max(...numbers);
    return min === max ? String(min) : `${min}–${max}`;
  } catch {
    return undefined;
  }
}

/**
 * Visual confirmation: scroll to the first and last changed paragraphs, then
 * restore the caller's selection. Best-effort only - a failed selection must
 * never fail the document operation that already succeeded.
 */
async function flashChangedParagraphs(
  context: Word.RequestContext,
  selection: Word.Range,
  paragraphs: Word.ParagraphCollection,
  indexes: number[]
): Promise<void> {
  if (indexes.length === 0) {
    return;
  }
  const pause = (ms: number): Promise<void> =>
    new Promise((resolve) => setTimeout(resolve, ms));
  try {
    const ordered = [...indexes].sort((a, b) => a - b);
    paragraphs.items[ordered[0]].getRange().select();
    await context.sync();
    await pause(350);
    const last = ordered[ordered.length - 1];
    if (last !== ordered[0]) {
      paragraphs.items[last].getRange().select();
      await context.sync();
      await pause(350);
    }
    selection.select();
    await context.sync();
  } catch {
    // Visual feedback is optional; the edit is already saved.
  }
}

/**
 * Pure OOXML helper: superscript ordinal suffixes (1st, 2nd, 3rd, 4th … 200th)
 * inside a paragraph's OOXML. A suffix that does not agree with its number
 * (1rd, 2st, 11st, 12nd, 13rd) is corrected in the same pass. Suffixes already
 * marked superscript in their own run ("1" + superscript "rd") are repaired
 * in place. Ordinals split across runs where the suffix is not superscript are
 * left for the caller to count as skipped.
 */
export function superscriptOrdinalsInOoxml(xml: string): {
  xml: string;
  changed: number;
  corrected: number;
  fixedInPlace: number;
  found: number;
} {
  let changed = 0;
  let corrected = 0;
  let fixedInPlace = 0;
  let found = 0;

  // Pass 0: repair suffix runs that follow their number in an earlier text
  // node. This is the shape produced by an earlier Ordinals run (digits keep
  // their original run, suffix is a small superscript run), so a malformed
  // suffix must be fixable without rewriting the number's run.
  interface TextNode {
    start: number;
    end: number;
    attrs: string;
    text: string;
  }
  const nodes: TextNode[] = [];
  const nodeRe = /<w:t([^>]*)>([^<]*)<\/w:t>/g;
  let nodeMatch: RegExpExecArray | null;
  while ((nodeMatch = nodeRe.exec(xml)) !== null) {
    nodes.push({
      start: nodeMatch.index,
      end: nodeMatch.index + nodeMatch[0].length,
      attrs: nodeMatch[1],
      text: nodeMatch[2],
    });
  }
  // A tab/break/field/note marker between the digits and the suffix means they
  // are not one ordinal, even though they are adjacent text nodes.
  const separatorRe =
    /<w:(p|tab|br|cr|sym|drawing|pict|object|fldChar|instrText|footnoteReference|endnoteReference|commentReference|separator|continuationSeparator|lastRenderedPageBreak|softHyphen|noBreakHyphen)\b/;
  const repairs: TextNode[] = [];
  for (let i = 1; i < nodes.length; i++) {
    const prev = nodes[i - 1];
    const current = nodes[i];
    const suffixMatch = current.text.match(/^(st|nd|rd|th)\b/);
    if (!suffixMatch) {
      continue;
    }
    let digitsMatch = prev.text.match(/(\d+)$/);
    if (!digitsMatch) {
      continue;
    }
    if (separatorRe.test(xml.substring(prev.end, current.start))) {
      continue;
    }
    const runStart = Math.max(
      xml.lastIndexOf("<w:r ", current.start),
      xml.lastIndexOf("<w:r>", current.start)
    );
    const runHead = xml.substring(runStart >= 0 ? runStart : 0, current.start);
    if (!/w:vertAlign\s+w:val=["']superscript["']/.test(runHead)) {
      continue;
    }
    // A number can itself be split across runs; join trailing digits from
    // adjacent text nodes so 12 is read as 12 rather than as the tail 2.
    let numberText = digitsMatch[1];
    let prior = i - 1;
    while (prior > 0 && nodes[prior].text === numberText) {
      const before = nodes[prior - 1];
      const beforeDigits = before.text.match(/(\d+)$/);
      if (!beforeDigits) {
        break;
      }
      if (separatorRe.test(xml.substring(before.end, nodes[prior].start))) {
        break;
      }
      numberText = beforeDigits[1] + numberText;
      prior--;
      // If the preceding node held anything besides digits, the number began
      // inside that node and the join is complete.
      if (before.text !== beforeDigits[1]) {
        break;
      }
    }
    found++;
    const expected = ordinalSuffix(parseInt(numberText, 10));
    const suffix = suffixMatch[1];
    if (suffix === expected) {
      continue;
    }
    repairs.push({
      start: current.start,
      end: current.end,
      attrs: current.attrs,
      text: expected + current.text.substring(2),
    });
    corrected++;
    fixedInPlace++;
  }
  let baseXml = xml;
  for (let i = repairs.length - 1; i >= 0; i--) {
    const repair = repairs[i];
    baseXml =
      baseXml.substring(0, repair.start) +
      `<w:t${repair.attrs}>${repair.text}</w:t>` +
      baseXml.substring(repair.end);
  }

  const out = baseXml.replace(
    /<w:t([^>]*)>([^<]*)<\/w:t>/g,
    (full, attrs: string, text: string, offset: number, whole: string) => {
      if (!/\d(st|nd|rd|th)\b/.test(text)) {
        return full;
      }
      const runStart = Math.max(
        whole.lastIndexOf("<w:r ", offset),
        whole.lastIndexOf("<w:r>", offset)
      );
      const runHead = whole.substring(runStart >= 0 ? runStart : 0, offset);
      const alreadySuperscript = /w:vertAlign\s+w:val=["']superscript["']/.test(runHead);
      if (alreadySuperscript) {
        const fixed = text.replace(/\b(\d+)(st|nd|rd|th)\b/g, (_, digits: string, suffix: string) => {
          found++;
          const expected = ordinalSuffix(parseInt(digits, 10));
          if (suffix === expected) {
            return `${digits}${suffix}`;
          }
          corrected++;
          fixedInPlace++;
          return `${digits}${expected}`;
        });
        return fixed === text ? full : `<w:t${attrs}>${fixed}</w:t>`;
      }
      // Preserve the original run properties for the continuing text.
      const rprMatch = runHead.match(/<w:rPr>[\s\S]*?<\/w:rPr>/);
      const rpr = rprMatch ? rprMatch[0] : "";
      // Splitting a run leaves the continuation starting with the spaces after
      // the suffix. Without xml:space="preserve" Word trims them on insert.
      const preserveAttrs = /\bxml:space\s*=/.test(attrs)
        ? attrs
        : `${attrs} xml:space="preserve"`;
      const replaced = text.replace(/\b(\d+)(st|nd|rd|th)\b/g, (_, digits: string, suffix: string) => {
        found++;
        const expected = ordinalSuffix(parseInt(digits, 10));
        if (suffix !== expected) {
          corrected++;
        }
        changed++;
        const nextSuffix = suffix === expected ? suffix : expected;
        return (
          `${digits}</w:t></w:r>` +
          `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>` +
          `<w:t${preserveAttrs}>${nextSuffix}</w:t></w:r>` +
          `<w:r>${rpr}<w:t${preserveAttrs}>`
        );
      });
      return replaced === text ? full : `<w:t${preserveAttrs}>${replaced}</w:t>`;
    }
  );
  return { xml: out, changed, corrected, fixedInPlace, found };
}

export async function superscriptOrdinals(
  applyTo: "selection" | "document" = "selection"
): Promise<{
  data?: {
    found: number;
    changed: number;
    skipped: number;
    corrected: number;
    pages?: string;
  };
  error?: string;
}> {
  return safeWordRun(async (context) => {
    const selection = context.document.getSelection();
    const paragraphs =
      applyTo === "selection"
        ? selection.paragraphs
        : context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();
    if (applyTo === "selection" && paragraphs.items.length === 0) {
      throw new Error("No text selected. Select text before applying this operation.");
    }

    // Fetch OOXML only for paragraphs containing ordinal candidates; a
    // whole-document getOoxml batch can exceed Word's payload limit.
    const candidates: { index: number; count: number }[] = [];
    let found = 0;
    for (let i = 0; i < paragraphs.items.length; i++) {
      const matches = paragraphs.items[i].text.match(/\b\d+(?:st|nd|rd|th)\b/g) ?? [];
      if (matches.length > 0) {
        candidates.push({ index: i, count: matches.length });
        found += matches.length;
      }
    }
    if (candidates.length === 0) {
      return { found: 0, changed: 0, skipped: 0, corrected: 0 };
    }
    const ooxmls = candidates.map((c) => paragraphs.items[c.index].getOoxml());
    await context.sync();

    const planned: {
      index: number;
      count: number;
      changed: number;
      corrected: number;
      fixedInPlace: number;
      xml: string;
    }[] = [];
    for (let k = 0; k < candidates.length; k++) {
      const { index, count } = candidates[k];
      const pkg = ooxmls[k].value;
      const fragment = extractParagraphFragment(pkg);
      const patched = fragment === null ? null : superscriptOrdinalsInOoxml(fragment);
      const xml =
        patched !== null && (patched.changed > 0 || patched.corrected > 0)
          ? replaceBodyParagraph(pkg, patched.xml)
          : null;
      if (patched !== null && xml !== null) {
        planned.push({
          index,
          count,
          changed: patched.changed,
          corrected: patched.corrected,
          fixedInPlace: patched.fixedInPlace,
          xml,
        });
      }
    }
    const failed = await applyParagraphPatches(
      context,
      applyTo,
      planned.map((p) => ({ index: p.index, xml: p.xml, next: "", text: "" }))
    );
    const failedIndexes = new Set(failed.map((f) => f.index));
    let changed = 0;
    let corrected = 0;
    const changedIndexes: number[] = [];
    for (const p of planned) {
      if (failedIndexes.has(p.index)) {
        continue;
      }
      // A suffix repaired inside an already-superscript run still changes the
      // document, so it counts toward "changed" as well as "corrected".
      changed += p.changed + p.fixedInPlace;
      corrected += p.corrected;
      changedIndexes.push(p.index);
    }
    // Text-box content can live inside a paragraph's OOXML without appearing
    // in Paragraph.text; keep the report internally consistent in that case.
    found = Math.max(found, changed);
    const skipped = Math.max(0, found - changed);
    const pages = await pageSpanFor(context, paragraphs, changedIndexes);
    if (applyTo === "selection") {
      await flashChangedParagraphs(context, selection, paragraphs, changedIndexes);
    }
    return { found, changed, skipped, corrected, pages };
  });
}
