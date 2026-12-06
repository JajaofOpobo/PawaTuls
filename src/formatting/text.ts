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
import { getSelectionOrThrow, getSelectionParagraphsOrThrow, safeWordRun } from "../shared/wordUtils";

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

export async function collapseMultipleSpaces(): Promise<{ error?: string }> {
  return rewriteSelectionText((text) => {
    const next = text.replace(/ {2,}/g, " ");
    return next === text ? null : next;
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
  transform: (text: string) => string | null
): Promise<{ error?: string }> {
  return safeWordRun(async (context) => {
    const selection = await getSelectionOrThrow(context);
    const paragraphs = selection.paragraphs;
    paragraphs.load("items/text");
    await context.sync();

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
      return;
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
  });
}

/**
 * Pure OOXML helper: superscript ordinal suffixes (1st, 2nd, 3rd, 4th … 200th)
 * inside a paragraph's OOXML. Only matches fully inside a single <w:t>;
 * cross-run matches are left for the caller to count as skipped. Runs that are
 * already superscript are left untouched. Returns the patched XML and the
 * number of suffixes rewritten.
 */
export function superscriptOrdinalsInOoxml(xml: string): { xml: string; changed: number } {
  let changed = 0;
  const out = xml.replace(
    /<w:t([^>]*)>([^<]*)<\/w:t>/g,
    (full, attrs: string, text: string, offset: number, whole: string) => {
      if (!/\d(st|nd|rd|th)\b/.test(text)) {
        return full;
      }
      const runStart = Math.max(
        whole.lastIndexOf("<w:r ", offset),
        whole.lastIndexOf("<w:r>", offset)
      );
      if (
        runStart >= 0 &&
        /w:vertAlign\s+w:val="superscript"/.test(whole.substring(runStart, offset))
      ) {
        return full;
      }
      // Preserve the original run properties for the continuing text.
      const rprMatch = whole
        .substring(runStart >= 0 ? runStart : 0, offset)
        .match(/<w:rPr>[\s\S]*?<\/w:rPr>/);
      const rpr = rprMatch ? rprMatch[0] : "";
      // Splitting a run leaves the continuation starting with the spaces after
      // the suffix. Without xml:space="preserve" Word trims them on insert.
      const preserveAttrs = /\bxml:space\s*=/.test(attrs)
        ? attrs
        : `${attrs} xml:space="preserve"`;
      const replaced = text.replace(/\b(\d+)(st|nd|rd|th)\b/g, (_, digits: string, suffix: string) => {
        changed++;
        return (
          `${digits}</w:t></w:r>` +
          `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr>` +
          `<w:t${preserveAttrs}>${suffix}</w:t></w:r>` +
          `<w:r>${rpr}<w:t${preserveAttrs}>`
        );
      });
      return replaced === text ? full : `<w:t${preserveAttrs}>${replaced}</w:t>`;
    }
  );
  return { xml: out, changed };
}

export async function superscriptOrdinals(
  applyTo: "selection" | "document" = "selection"
): Promise<{ data?: { changed: number; skipped: number }; error?: string }> {
  return safeWordRun(async (context) => {
    const paragraphs =
      applyTo === "selection"
        ? await getSelectionParagraphsOrThrow(context)
        : context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();

    // Fetch OOXML only for paragraphs containing ordinal candidates; a
    // whole-document getOoxml batch can exceed Word's payload limit.
    const candidates: { index: number; count: number }[] = [];
    for (let i = 0; i < paragraphs.items.length; i++) {
      const matches = paragraphs.items[i].text.match(/\b\d+(?:st|nd|rd|th)\b/g) ?? [];
      if (matches.length > 0) {
        candidates.push({ index: i, count: matches.length });
      }
    }
    if (candidates.length === 0) {
      return { changed: 0, skipped: 0 };
    }
    const ooxmls = candidates.map((c) => paragraphs.items[c.index].getOoxml());
    await context.sync();

    const planned: { index: number; count: number; changed: number; xml: string }[] = [];
    let skipped = 0;
    for (let k = 0; k < candidates.length; k++) {
      const { index, count } = candidates[k];
      const pkg = ooxmls[k].value;
      const fragment = extractParagraphFragment(pkg);
      const patched = fragment === null ? null : superscriptOrdinalsInOoxml(fragment);
      const xml =
        patched !== null && patched.changed > 0 ? replaceBodyParagraph(pkg, patched.xml) : null;
      if (patched !== null && xml !== null) {
        planned.push({ index, count, changed: patched.changed, xml });
        skipped += count - patched.changed;
      } else {
        skipped += count;
      }
    }
    const failed = await applyParagraphPatches(
      context,
      applyTo,
      planned.map((p) => ({ index: p.index, xml: p.xml, next: "", text: "" }))
    );
    const failedIndexes = new Set(failed.map((f) => f.index));
    let changed = 0;
    for (const p of planned) {
      if (failedIndexes.has(p.index)) {
        skipped += p.count;
      } else {
        changed += p.changed;
      }
    }
    return { changed, skipped };
  });
}
