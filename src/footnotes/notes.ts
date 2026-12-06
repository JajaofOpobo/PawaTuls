/**
 * notes.ts — Phase 37: management of existing genuine Word notes.
 * (Footnote *detection* of pasted inline markers lives in scanner/matcher/
 * converter; this module operates on real NoteItem collections.)
 *
 * API notes (verified against @types/office-js):
 * - body.footnotes / body.endnotes are NoteItemCollections; NoteItem has
 *   body (note content), reference (body mark range), delete().
 * - There is NO endnote-insert API, so footnote→endnote conversion (a KuTools
 *   feature) is infeasible — documented in docs/KUTOOLS_COVERAGE.md.
 * - convertEndnoteToText reads the ACTUAL reference number (KuTools synthesized
 *   it from the loop index and covered only 2 of ~9 number styles — AUDIT.md).
 */
import { safeWordRun } from "../shared/wordUtils";
import { toAlpha, toRoman } from "../formatting/numbering";

export type EndnoteNumberFormat =
  | "decimal"
  | "lowerRoman"
  | "upperRoman"
  | "lowerLetter"
  | "upperLetter";

/**
 * Word does not expose the displayed endnote number through NoteItem.reference
 * (its text is only the U+0002 reference control character). Read the note
 * numbering format from the body OOXML's endnotePr instead and compute the
 * number from the note's document-order position.
 */
export function endnoteNumberingFromOoxml(xml: string): {
  format: EndnoteNumberFormat;
  start: number;
} {
  const blocks = xml.match(/<w:endnotePr\b[\s\S]*?<\/w:endnotePr>/g);
  const block = blocks !== null && blocks.length > 0 ? blocks[blocks.length - 1] : "";
  const fmt = block.match(/<w:numFmt\s+w:val="([^"]+)"/)?.[1];
  const startText = block.match(/<w:numStart\s+w:val="(\d+)"/)?.[1];
  const format =
    fmt !== undefined &&
    /^(decimal|lowerRoman|upperRoman|lowerLetter|upperLetter)$/.test(fmt)
      ? (fmt as EndnoteNumberFormat)
      : "decimal";
  return { format, start: startText !== undefined ? parseInt(startText, 10) : 1 };
}

export function formatEndnoteNumber(value: number, format: EndnoteNumberFormat): string {
  switch (format) {
    case "lowerRoman":
      return toRoman(value);
    case "upperRoman":
      return toRoman(value).toUpperCase();
    case "lowerLetter":
      return toAlpha(value);
    case "upperLetter":
      return toAlpha(value).toUpperCase();
    default:
      return String(value);
  }
}

function noteBodyText(raw: string): string {
  // Strip the leading U+0002 note-reference mark (plus any stray control
  // characters) before transcribing the note content into the body.
  return raw.replace(/^[\u0000-\u0008\u000B\u000C\u000E-\u001F]+/, "").trim();
}

async function removeNotes(
  kind: "footnote" | "endnote"
): Promise<{ data?: number; error?: string }> {
  return safeWordRun(async (context) => {
    const body = context.document.body;
    const collection = kind === "footnote" ? body.footnotes : body.endnotes;
    collection.load("items");
    await context.sync();
    const items = collection.items.slice().reverse();
    for (const note of items) {
      note.delete();
    }
    await context.sync();
    return items.length;
  });
}

export async function removeFootnotes(): Promise<{ data?: number; error?: string }> {
  return removeNotes("footnote");
}

export async function removeEndnotes(): Promise<{ data?: number; error?: string }> {
  return removeNotes("endnote");
}

export async function convertEndnoteToText(): Promise<{
  data?: number;
  error?: string;
}> {
  return safeWordRun(async (context) => {
    const body = context.document.body;
    const ooxml = body.getOoxml();
    const endnotes = body.endnotes;
    endnotes.load("items");
    await context.sync();
    const items = endnotes.items.slice();
    const numbering = endnoteNumberingFromOoxml(ooxml.value);

    // Snapshot numbers + texts first (forward), so later mutations cannot skew them.
    const snapshots: { number: string; text: string }[] = [];
    for (const note of items) {
      note.reference.load("text");
      note.body.load("text");
    }
    await context.sync();
    items.forEach((note, i) => {
      snapshots.push({
        number: formatEndnoteNumber(numbering.start + i, numbering.format),
        text: noteBodyText(note.body.text),
      });
    });

    // Transcribe at document end (forward).
    for (const snap of snapshots) {
      body.insertText(`\n${snap.number}. ${snap.text}`, Word.InsertLocation.end);
    }
    await context.sync();

    // Replace each reference mark in place, then delete notes (both reverse).
    for (let i = items.length - 1; i >= 0; i--) {
      items[i].reference.insertText(`[${snapshots[i].number}]`, Word.InsertLocation.replace);
    }
    await context.sync();
    for (let i = items.length - 1; i >= 0; i--) {
      items[i].delete();
    }
    await context.sync();
    return items.length;
  });
}
