/**
 * removal.ts — Phase 35: KuTools-parity removal operations.
 * Every function takes applyTo ("selection" | "document", default "document")
 * and returns { data?: number } (items removed/changed). Structural deletions
 * confirm in UI (Phase 36), never here. Table/cell structure is only ever
 * mutated through table APIs or balanced OOXML surgery — never by deleting
 * cell-terminating paragraphs (audit lesson).
 */
import { safeWordRun } from "../shared/wordUtils";
import {
  applyParagraphPatches,
  extractParagraphFragment,
  replaceBodyParagraph,
  type ParagraphPatch,
} from "./text";

export type RemovalScope = "selection" | "document";

function countMatches(xml: string, re: RegExp): number {
  return (xml.match(re) || []).length;
}

/** Ten packages (~3.8 MB) per sync stays below Word's batch payload limit. */
const OOXML_BATCH = 10;

export interface ParagraphTransformContext {
  /** True when the paragraph is a cell paragraph inside a <w:tbl>. */
  inTable: boolean;
}

/**
 * Apply `transform` to every top-level <w:p> inside an XML fragment (the
 * document body, or a selection package). Paragraphs inside table cells are
 * top-level; paragraphs inside text boxes are nested in an outer paragraph and
 * are transformed together with it. Handles <w:p> nesting correctly instead of
 * stopping at the first </w:p>.
 */
export function transformParagraphsInXml(
  xml: string,
  transform: (
    fragment: string,
    context: ParagraphTransformContext
  ) => { xml: string; count: number }
): { xml: string; count: number } {
  const re = /<w:p(?=[\s/>])[^>]*?(\/?)>|<\/w:p>|<w:tbl(?=[\s/>])[^>]*?(\/?)>|<\/w:tbl>/g;
  let out = "";
  let cursor = 0;
  let paraStart = -1;
  let depth = 0;
  let tableDepth = 0;
  let count = 0;
  let match: RegExpExecArray | null;
  while ((match = re.exec(xml)) !== null) {
    const tag = match[0];
    if (tag === "</w:p>") {
      if (depth === 0) continue;
      depth--;
      if (depth === 0 && paraStart >= 0) {
        const end = match.index + tag.length;
        const result = transform(xml.slice(paraStart, end), { inTable: tableDepth > 0 });
        if (result.count > 0) {
          out += xml.slice(cursor, paraStart) + result.xml;
          cursor = end;
          count += result.count;
        }
        paraStart = -1;
      }
    } else if (tag === "</w:tbl>") {
      if (tableDepth > 0) tableDepth--;
    } else if (tag.startsWith("<w:tbl")) {
      if (match[2] !== "/") tableDepth++;
    } else {
      const selfClosing = match[1] === "/";
      if (depth === 0) {
        if (selfClosing) {
          const result = transform(tag, { inTable: tableDepth > 0 });
          if (result.count > 0) {
            out += xml.slice(cursor, match.index) + result.xml;
            cursor = match.index + tag.length;
            count += result.count;
          }
          continue;
        }
        paraStart = match.index;
      }
      if (!selfClosing) depth++;
    }
  }
  if (cursor === 0) return { xml, count: 0 };
  out += xml.slice(cursor);
  return { xml: out, count };
}

/**
 * Rewrite every paragraph of the document in a single body OOXML round-trip.
 * Per-paragraph getOoxml batches accumulate inside one Word.run context and
 * eventually fail with GeneralException near the end of a 200+ paragraph
 * document; one body package is small (~200 KB) and also covers paragraphs
 * inside tables, which body.paragraphs omits.
 */
export function transformBodyPackage(
  pkg: string,
  transform: (
    fragment: string,
    context: ParagraphTransformContext
  ) => { xml: string; count: number }
): { xml: string; count: number } | null {
  const part = Math.max(
    pkg.indexOf('pkg:name="/word/document.xml"'),
    pkg.indexOf("pkg:name='/word/document.xml'")
  );
  const bodyStart = pkg.indexOf("<w:body", part >= 0 ? part : 0);
  if (bodyStart < 0) return null;
  const bodyClose = pkg.indexOf("</w:body>", bodyStart);
  if (bodyClose < 0) return null;
  const bodyEnd = bodyClose + "</w:body>".length;
  const transformed = transformParagraphsInXml(pkg.slice(bodyStart, bodyEnd), transform);
  if (transformed.count === 0) return { xml: pkg, count: 0 };
  return {
    xml: pkg.slice(0, bodyStart) + transformed.xml + pkg.slice(bodyEnd),
    count: transformed.count,
  };
}

async function rewriteDocumentParagraphs(
  context: Word.RequestContext,
  transform: (
    fragment: string,
    context: ParagraphTransformContext
  ) => { xml: string; count: number }
): Promise<number> {
  const body = context.document.body;
  const pkg = body.getOoxml();
  await context.sync();
  const result = transformBodyPackage(pkg.value, transform);
  if (result === null) {
    throw new Error("Could not locate the document body in its OOXML package.");
  }
  if (result.count > 0) {
    body.insertOoxml(result.xml, Word.InsertLocation.replace);
    await context.sync();
  }
  return result.count;
}

/**
 * Batch OOXML rewrite over the resolved paragraphs. Document scope uses one
 * body package; selection scope keeps per-paragraph batching because the
 * selection is not addressable as a body package.
 */
async function rewriteParagraphs(
  context: Word.RequestContext,
  applyTo: RemovalScope,
  transform: (
    fragment: string,
    context: ParagraphTransformContext
  ) => { xml: string; count: number }
): Promise<number> {
  if (applyTo === "document") {
    return rewriteDocumentParagraphs(context, transform);
  }
  const acquire = (): Word.ParagraphCollection =>
    context.document.getSelection().paragraphs;

  // NOTE: collection items must be loaded before use — unloaded access yields
  // an empty array and the op would silently no-op on document scope.
  const paragraphs = acquire();
  paragraphs.load("items/text");
  await context.sync();
  const total = paragraphs.items.length;

  // Read every package before applying anything. Leaving the document
  // untouched during this loop keeps the paragraph proxies current, so no
  // re-acquisition is needed and each batch costs one sync instead of three.
  const patches: (ParagraphPatch & { count: number })[] = [];
  const collect = (start: number, ooxmls: OfficeExtension.ClientResult<string>[]): void => {
    for (let i = 0; i < ooxmls.length; i++) {
      const pkg = ooxmls[i].value;
      // Patch only the paragraph fragment, then splice it back into the
      // package: patching the raw package would also touch styles/footnotes,
      // and Word rejects a bare <w:p> fragment in insertOoxml.
      const fragment = extractParagraphFragment(pkg);
      if (fragment === null) continue;
      const result = transform(fragment, { inTable: false });
      if (result.count === 0 || result.xml === fragment) continue;
      const xml = replaceBodyParagraph(pkg, result.xml);
      if (xml === null) continue;
      patches.push({
        index: start + i,
        xml,
        next: "",
        text: paragraphs.items[start + i].text,
        count: result.count,
      });
    }
  };
  // A batch that trips Word's payload limit is split in half and retried down
  // to single paragraphs, so one oversized paragraph cannot block the rest.
  const fetchRange = async (start: number, end: number): Promise<void> => {
    try {
      const ooxmls: OfficeExtension.ClientResult<string>[] = [];
      for (let i = start; i < end; i++) {
        ooxmls.push(paragraphs.items[i].getOoxml());
      }
      await context.sync();
      collect(start, ooxmls);
    } catch (err) {
      if (end - start <= 1) {
        throw new Error(
          `OOXML read failed for paragraph ${start}: ${err instanceof Error ? err.message : String(err)}`
        );
      }
      const mid = Math.floor((start + end) / 2);
      await fetchRange(start, mid);
      await fetchRange(mid, end);
    }
  };
  for (let start = 0; start < total; start += OOXML_BATCH) {
    await fetchRange(start, Math.min(start + OOXML_BATCH, total));
  }
  if (patches.length === 0) return 0;
  const failed = await applyParagraphPatches(context, applyTo, patches);
  const failedIndexes = new Set(failed.map((f) => f.index));
  let changed = 0;
  for (const patch of patches) {
    if (!failedIndexes.has(patch.index)) changed += patch.count;
  }
  return changed;
}

export function stripBreaks(xml: string, type: "page" | "column"): { xml: string; count: number } {
  const re = new RegExp(
    `<w:br\\b(?=[^>]*\\bw:type\\s*=\\s*["']${type}["'])[^>]*(?:\\/>|>\\s*<\\/w:br>)`,
    "g"
  );
  return { xml: xml.replace(re, ""), count: countMatches(xml, re) };
}

export async function removePageBreaks(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => rewriteParagraphs(context, applyTo, (xml) => stripBreaks(xml, "page")));
}

export async function removeColumnBreaks(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => rewriteParagraphs(context, applyTo, (xml) => stripBreaks(xml, "column")));
}

export async function removeSectionBreaks(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  // Removing a section break merges the section into the previous one (same as
  // KuTools). Page setup of the trailing section is intentionally dropped.
  return safeWordRun(async (context) =>
    rewriteParagraphs(context, applyTo, (xml) => {
      const re = /<w:sectPr\b[\s\S]*?<\/w:sectPr>/g;
      return { xml: xml.replace(re, ""), count: countMatches(xml, re) };
    })
  );
}

export async function removeAllBreaks(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  // Sequential Word.run calls (Word.run cannot nest); aborts on first error.
  const a = await removePageBreaks(applyTo);
  if (a.error) {
    return a;
  }
  const b = await removeColumnBreaks(applyTo);
  if (b.error) {
    return b;
  }
  const c = await removeSectionBreaks(applyTo);
  if (c.error) {
    return c;
  }
  return { data: (a.data ?? 0) + (b.data ?? 0) + (c.data ?? 0) };
}

export async function removeHiddenText(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) =>
    rewriteParagraphs(context, applyTo, stripHiddenRuns)
  );
}

export function stripHiddenRuns(xml: string): { xml: string; count: number } {
  const re = /<w:r\b[^>]*>[\s\S]*?<\/w:r>/g;
  let count = 0;
  const out = xml.replace(re, (run) => {
    const hidden = run.match(/<w:vanish\b([^>]*)\/>/);
    if (!hidden || /\bw:val\s*=\s*["'](?:0|false|off)["']/i.test(hidden[1])) return run;
    count++;
    return "";
  });
  return { xml: out, count };
}

export async function removeComments(): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => {
    const comments = context.document.body.getComments();
    comments.load("items");
    await context.sync();
    const items = comments.items.slice().reverse();
    for (const comment of items) {
      comment.delete();
    }
    await context.sync();
    return items.length;
  });
}

/**
 * A Word drop cap is a <w:framePr> element carrying a w:dropCap attribute
 * (there is no <w:dropCap> element). Removing the frame properties is exactly
 * what Word's Drop Cap > None does.
 */
export function stripDropCaps(xml: string): { xml: string; count: number } {
  const re = /<w:framePr\b[^>]*\bw:dropCap\s*=\s*["'][^"']*["'][^>]*\/>/g;
  return { xml: xml.replace(re, ""), count: countMatches(xml, re) };
}

export async function removeDropCap(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => rewriteParagraphs(context, applyTo, stripDropCaps));
}

/** Frames are <w:framePr> too; drop caps are left to the dedicated command. */
export function stripFrames(xml: string): { xml: string; count: number } {
  const re = /<w:framePr\b[^>]*\/>/g;
  let count = 0;
  const out = xml.replace(re, (frame) => {
    if (/\bw:dropCap\s*=/.test(frame)) return frame;
    count++;
    return "";
  });
  return { xml: out, count };
}

export async function removeFrames(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => rewriteParagraphs(context, applyTo, stripFrames));
}

export async function removePictures(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  // <w:drawing> elements never nest, so non-greedy removal is balanced.
  return safeWordRun(async (context) =>
    rewriteParagraphs(context, applyTo, (xml) => {
      const re = /<w:drawing\b[^>]*>[\s\S]*?<pic:pic\b[\s\S]*?<\/w:drawing>/g;
      return { xml: xml.replace(re, ""), count: countMatches(xml, re) };
    })
  );
}

export async function removeTextBoxes(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) =>
    rewriteParagraphs(context, applyTo, stripTextBoxContainers)
  );
}

export function stripTextBoxContainers(xml: string): { xml: string; count: number } {
  const re = /<(w:pict|w:drawing)\b[^>]*>[\s\S]*?<\/\1>/g;
  let count = 0;
  const out = xml.replace(re, (container) => {
    if (!/<w:txbxContent\b/.test(container)) return container;
    count++;
    return "";
  });
  return { xml: out, count };
}

export async function removeTables(): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => {
    const tables = context.document.body.tables;
    tables.load("items");
    await context.sync();
    const items = tables.items.slice().reverse();
    for (const table of items) {
      table.delete();
    }
    await context.sync();
    return items.length;
  });
}

export async function removeEmptyTableRows(): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => {
    const tables = context.document.body.tables;
    tables.load("items");
    await context.sync();
    let deleted = 0;
    for (const table of tables.items) {
      const rows = table.rows;
      rows.load("items, values");
      await context.sync();
      for (let i = rows.items.length - 1; i >= 0; i--) {
        const cells = rows.items[i].values;
        const empty = cells.every((row) => row.every((cell) => cell.trim() === ""));
        if (empty) {
          rows.items[i].delete();
          deleted++;
        }
      }
    }
    await context.sync();
    return deleted;
  });
}

export async function removeEmptyTableColumns(): Promise<{ data?: number; error?: string }> {
  // TableRow.values is a 2D array with one entry per row: values[0][c] is the
  // text of column c. (Treating values.length as the column count only ever
  // evaluated column 0 — fixed.)
  return safeWordRun(async (context) => {
    const tables = context.document.body.tables;
    tables.load("items");
    await context.sync();
    let deleted = 0;
    for (const table of tables.items) {
      const rows = table.rows;
      rows.load("items, values");
      await context.sync();
      if (rows.items.length === 0) {
        continue;
      }
      const colCount = Math.min(
        ...rows.items.map((r) => (r.values[0] ?? []).length)
      );
      if (colCount === 0) {
        continue;
      }
      const firstCells = rows.items[0].cells;
      firstCells.load("items");
      await context.sync();
      for (let c = Math.min(colCount, firstCells.items.length) - 1; c >= 0; c--) {
        const allEmpty = rows.items.every((row) => {
          const cells = row.values[0] ?? [];
          return (cells[c] ?? "").trim() === "";
        });
        if (allEmpty) {
          firstCells.items[c].deleteColumn();
          deleted++;
        }
      }
    }
    await context.sync();
    return deleted;
  });
}

export async function removeContentControls(
  keepText = true
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => {
    const controls = context.document.body.getContentControls();
    controls.load("items");
    await context.sync();
    const items = controls.items.slice().reverse();
    for (const control of items) {
      control.delete(keepText);
    }
    await context.sync();
    return items.length;
  });
}

export async function removeBookmarks(): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => {
    const names = context.document.body.getRange().getBookmarks();
    await context.sync();
    const list = names.value.slice();
    for (const name of list) {
      context.document.deleteBookmark(name);
    }
    await context.sync();
    return list.length;
  });
}

export async function removeHyperlinks(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  // Unwrap <w:hyperlink> elements, keeping display content (same outcome as
  // Hyperlink.Delete in COM). Elements never nest.
  return safeWordRun(async (context) =>
    rewriteParagraphs(context, applyTo, (xml) => {
      const re = /<w:hyperlink\b[^>]*>([\s\S]*?)<\/w:hyperlink>/g;
      return { xml: xml.replace(re, "$1"), count: countMatches(xml, re) };
    })
  );
}

export function isHorizontalRuleParagraph(text: string, fragment: string): boolean {
  const trimmed = text.trim();
  if (/^[-_=]{3,}$/.test(trimmed)) return true;
  // A border-only empty paragraph is a drawn horizontal line. A heading with a
  // bottom border has visible text and must never be deleted by this command.
  return trimmed === "" && /<w:pBdr[\s\S]*?<w:bottom[\s>/]/.test(fragment);
}

export async function removeHorizontalLines(): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) =>
    rewriteDocumentParagraphs(context, (fragment, transformContext) => {
      // Audit lesson: cell borders are normal table formatting — never delete
      // in-table paragraphs for having borders.
      if (transformContext.inTable) return { xml: fragment, count: 0 };
      const text = fragment.replace(/<[^>]*>/g, "").trim();
      if (!isHorizontalRuleParagraph(text, fragment)) return { xml: fragment, count: 0 };
      return { xml: "", count: 1 };
    })
  );
}

export async function removeExtraDocumentSpacing(): Promise<{
  data?: number;
  error?: string;
}> {
  return safeWordRun(async (context) => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("spaceBefore, spaceAfter");
    await context.sync();
    let adjusted = 0;
    for (const para of paragraphs.items) {
      if (para.spaceBefore > 12 || para.spaceAfter > 12) {
        if (para.spaceBefore > 12) para.spaceBefore = 6;
        if (para.spaceAfter > 12) para.spaceAfter = 6;
        adjusted++;
      }
    }
    await context.sync();
    return adjusted;
  });
}


/**
 * Replace in-run <w:tab/> elements with spaces inside the paragraph OOXML so
 * every character keeps its run formatting (insertText would regenerate runs).
 * Tab-stop definitions (<w:tabs>) are protected: they are layout, not text.
 */
export function tabsToSpacesInOoxml(xml: string): { xml: string; count: number } {
  let count = 0;
  const blocks: string[] = [];
  let out = xml.replace(/<w:tabs\b[\s\S]*?<\/w:tabs>/g, (block) => {
    blocks.push(block);
    return `\u0000TABS${blocks.length - 1}\u0000`;
  });
  out = out.replace(/<w:tab\b[^>]*\/>/g, () => {
    count++;
    return '<w:t xml:space="preserve"> </w:t>';
  });
  out = out.replace(/(<w:t\b[^>]*>)([^<]*)(<\/w:t>)/g, (full, open, text, close) => {
    if (!text.includes("\t")) return full;
    count += (text.match(/\t/g) ?? []).length;
    return open + text.replace(/\t/g, " ") + close;
  });
  out = out.replace(/\u0000TABS(\d+)\u0000/g, (_, index: string) => blocks[Number(index)]);
  return { xml: out, count };
}

export async function tabToSpace(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => rewriteParagraphs(context, applyTo, tabsToSpacesInOoxml));
}

/**
 * Collapse two or more consecutive manual line breaks (an empty visual line)
 * down to one. Paragraph.text does not expose <w:br/> at all, so this has to
 * run on the OOXML. Page and column breaks are never touched.
 */
export function collapseManualLineBreaksInOoxml(xml: string): { xml: string; count: number } {
  const re = /<w:br\b(?![^>]*\bw:type\s*=\s*["'](?:page|column)["'])[^>]*\/>/g;
  const breaks: { start: number; end: number }[] = [];
  let match: RegExpExecArray | null;
  while ((match = re.exec(xml)) !== null) {
    breaks.push({ start: match.index, end: match.index + match[0].length });
  }
  if (breaks.length < 2) return { xml, count: 0 };
  const removals: { start: number; end: number }[] = [];
  // Walk backwards: when a run of three breaks is found this keeps the first
  // one and removes every following break.
  for (let i = breaks.length - 1; i >= 1; i--) {
    const between = xml.slice(breaks[i - 1].end, breaks[i].start);
    // Only markup and whitespace may sit between two breaks for the line to be
    // blank. Visible text, tabs, drawings, fields, or another break mean the
    // lines carry content and must be preserved.
    const hasStructure =
      /<w:(?:br|tab|ptab|drawing|pict|object|fldChar|instrText|sectPr)\b/.test(between);
    if (hasStructure || between.replace(/<[^>]*>/g, "").trim() !== "") continue;
    removals.push(breaks[i]);
  }
  if (removals.length === 0) return { xml, count: 0 };
  removals.sort((a, b) => a.start - b.start);
  let out = "";
  let cursor = 0;
  for (const removal of removals) {
    out += xml.slice(cursor, removal.start);
    cursor = removal.end;
  }
  out += xml.slice(cursor);
  return { xml: out, count: removals.length };
}

export async function removeEmptyLines(
  applyTo: RemovalScope = "document"
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) =>
    rewriteParagraphs(context, applyTo, collapseManualLineBreaksInOoxml)
  );
}
