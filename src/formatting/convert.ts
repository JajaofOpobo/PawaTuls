/**
 * convert.ts — Phase 14: conversion tools.
 *
 * API notes (verified against @types/office-js):
 * - Manual line break (Shift+Enter) === "\v" in body text; "\n" inserts a
 *   paragraph mark, "\v" a manual break.
 * - Word.Paragraph has no sub-range delete for the paragraph mark, so
 *   paragraphMarksToLineBreaks merges via selection OOXML: paragraph boundaries
 *   (</w:p><w:p…> + dropped pPr) become <w:br/>. Same end state as the plan's
 *   insert-and-merge description, formatting preserved.
 * - Word.Field has NO result range prop, so fieldCodesToText uses unlink()
 *   (replaces each field with its current result text) instead of the plan's
 *   insert-result-then-delete sequence. Same outcome.
 */
import { getSelectionParagraphsOrThrow, safeWordRun } from "../shared/wordUtils";

export async function lineBreaksToParagraphMarks(): Promise<{
  data?: number;
  error?: string;
}> {
  return safeWordRun(async (context) => {
    const hits = context.document.body.search("\v");
    hits.load("text");
    await context.sync();
    const count = hits.items.length;
    for (const hit of hits.items) {
      hit.insertText("\n", Word.InsertLocation.replace);
    }
    await context.sync();
    return count;
  });
}

interface RawParagraph {
  start: number;
  end: number;
  openTag: string;
  inner: string;
  selfClosing: boolean;
}

/** Collect only top-level <w:p> elements, skipping paragraphs nested in text boxes. */
function collectTopLevelParagraphs(xml: string): RawParagraph[] {
  const re = /<w:p(?=[\s/>])[^>]*?(\/?)>|<\/w:p>/g;
  const result: RawParagraph[] = [];
  let depth = 0;
  let start = -1;
  let openTag = "";
  let match: RegExpExecArray | null;
  while ((match = re.exec(xml)) !== null) {
    const tag = match[0];
    if (tag === "</w:p>") {
      if (depth === 0) continue;
      depth--;
      if (depth === 0 && start >= 0) {
        result.push({
          start,
          end: match.index + tag.length,
          openTag,
          inner: xml.slice(start + openTag.length, match.index),
          selfClosing: false,
        });
        start = -1;
      }
    } else {
      const selfClosing = match[1] === "/";
      if (depth === 0) {
        start = match.index;
        openTag = tag;
        if (selfClosing) {
          result.push({
            start,
            end: match.index + tag.length,
            openTag: tag,
            inner: "",
            selfClosing: true,
          });
          start = -1;
        }
      }
      if (!selfClosing) depth++;
    }
  }
  return result;
}

/**
 * Replace paragraph boundaries with manual line breaks inside a flat OPC
 * package's document part. The break must sit inside a run (<w:r><w:br/></w:r>);
 * a bare <w:br/> directly under <w:p> is rejected by insertOoxml. Only the
 * document part is edited so headers/styles are never touched.
 */
export function mergeParagraphBoundaries(pkg: string): string | null {
  const part = Math.max(
    pkg.indexOf('pkg:name="/word/document.xml"'),
    pkg.indexOf("pkg:name='/word/document.xml'")
  );
  const bodyStart = pkg.indexOf("<w:body", part >= 0 ? part : 0);
  if (bodyStart < 0) return null;
  const bodyClose = pkg.indexOf("</w:body>", bodyStart);
  if (bodyClose < 0) return null;
  const bodyEnd = bodyClose + "</w:body>".length;
  const body = pkg.slice(bodyStart, bodyEnd);
  const paragraphs = collectTopLevelParagraphs(body);
  if (paragraphs.length < 2) return pkg;
  for (const paragraph of paragraphs) {
    if (/<w:pPr>[\s\S]*?<w:sectPr[\s/>]/.test(paragraph.inner)) {
      throw new Error(
        "The selection crosses a section break. Convert one section at a time."
      );
    }
  }
  const first = paragraphs[0];
  const firstOpen = first.selfClosing
    ? first.openTag.replace(/\/>$/, ">")
    : first.openTag;
  const firstPPr = first.inner.match(/^<w:pPr>[\s\S]*?<\/w:pPr>/);
  const firstPPrXml = firstPPr ? firstPPr[0] : "";
  let merged = firstOpen + firstPPrXml + first.inner.slice(firstPPrXml.length);
  const rest = paragraphs.slice(1);
  // Word appends a self-closing empty paragraph for the final paragraph mark;
  // dropping it avoids a trailing blank line. Interior empty paragraphs are
  // kept, so they become a blank line between the surrounding text.
  while (
    rest.length > 0 &&
    rest[rest.length - 1].selfClosing &&
    rest[rest.length - 1].inner.trim() === ""
  ) {
    rest.pop();
  }
  for (const paragraph of rest) {
    const inner = paragraph.inner.replace(/^<w:pPr>[\s\S]*?<\/w:pPr>/, "");
    merged += "<w:r><w:br/></w:r>" + inner;
  }
  merged += "</w:p>";
  const last = paragraphs[paragraphs.length - 1];
  const newBody = body.slice(0, first.start) + merged + body.slice(last.end);
  return pkg.slice(0, bodyStart) + newBody + pkg.slice(bodyEnd);
}

export async function paragraphMarksToLineBreaks(): Promise<{
  data?: number;
  error?: string;
}> {
  return safeWordRun(async (context) => {
    const paragraphs = await getSelectionParagraphsOrThrow(context);
    if (paragraphs.items.length < 2) {
      return 0;
    }
    const selection = context.document.getSelection();
    const ooxml = selection.getOoxml();
    await context.sync();
    const xml = ooxml.value;
    if (/<w:tbl[\s>]/.test(xml)) {
      throw new Error("Selection contains a table. Convert paragraphs separately.");
    }
    const merged = mergeParagraphBoundaries(xml);
    if (merged === null) {
      throw new Error("Could not locate the selection body in its OOXML package.");
    }
    selection.insertOoxml(merged, Word.InsertLocation.replace);
    await context.sync();
    return paragraphs.items.length - 1;
  });
}

export async function fieldCodesToText(): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => {
    const fields = context.document.body.fields;
    fields.load("items");
    await context.sync();
    const count = fields.items.length;
    for (const field of fields.items) {
      field.unlink();
    }
    await context.sync();
    return count;
  });
}

export async function listToText(): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => {
    const paragraphs = await getSelectionParagraphsOrThrow(context);
    paragraphs.load("items/isListItem");
    await context.sync();
    const count = paragraphs.items.filter((para) => para.isListItem).length;
    for (const para of paragraphs.items) {
      para.detachFromList();
      para.leftIndent = 0;
      para.firstLineIndent = 0;
    }
    await context.sync();
    return count;
  });
}
