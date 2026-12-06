/**
 * scanner.ts — Phase 25: footnote detection scanner (read-only).
 * Returns raw markers + blocks for the matcher. Never mutates the document.
 *
 * Appendix G delta: existing genuine footnotes are counted (body paragraphs
 * exclude note stories, so no paragraph exclusion is needed) and reported.
 *
 * API notes (verified against @types/office-js):
 * - Search option is `matchWildcards` (the plan's `useWildcards` does not exist).
 * - All marker searches run per-paragraph so paragraphIndex is exact; every
 *   search is queued first and resolved with a single sync.
 * - Multi-digit superscript numbers may arrive as single-digit hits; consecutive
 *   single-digit hits in one paragraph are merged only when the joined text is
 *   verified adjacent in the paragraph text (else kept separate). Review-first
 *   design + matcher confidence absorb residual error.
 */
import { FootnoteBlock, FootnoteMarker, MarkerPattern } from "../shared/types";
import { safeWordRun } from "../shared/wordUtils";
import { detectAcademicShorthand, detectCitationSystems, detectMergeCandidate, detectReferenceSignals } from "./citations";
import { excludeMarkersInBlocks, excludeNativeLeadingMarkers } from "./matcher";

export interface CitationSystemCount {
  system: string;
  hits: number;
}

export interface ScanData {
  markers: FootnoteMarker[];
  blocks: FootnoteBlock[];
  separatorFound: boolean;
  separatorIndex: number;
  scanStartTime: number;
  existingFootnotes: number;
  citationSystems: CitationSystemCount[];
}

const CONTEXT_CHARS = 80;

export interface DigitHit {
  text: string;
  superscript: boolean;
}

export interface SuperscriptRun {
  number: number;
  text: string;
  index: number;
}

/**
 * Group superscript digit hits into note numbers. Word may return a multi-digit
 * number as one hit or as separate single-digit hits; separate hits are joined
 * only when their located positions are adjacent in the paragraph text. The
 * previous implementation grouped every single-digit hit in a paragraph and
 * verified adjacency only at flush time, so an earlier marker "1" could be
 * merged with a later "12" and split the latter into 1 + 2.
 *
 * Non-superscript hits still advance the text cursor: the digit search returns
 * every number in the paragraph, and using them keeps later locations aligned
 * past years, section numbers, and other ordinary digits.
 */
export function groupSuperscriptDigits(
  hits: DigitHit[],
  paragraphText: string
): SuperscriptRun[] {
  const runs: SuperscriptRun[] = [];
  let pending: { text: string; index: number }[] = [];
  let cursor = 0;
  const flush = (): void => {
    if (pending.length === 0) {
      return;
    }
    const text = pending.map((p) => p.text).join("");
    runs.push({ number: parseInt(text, 10), text, index: pending[0].index });
    pending = [];
  };
  for (const hit of hits) {
    const index = paragraphText.indexOf(hit.text, cursor);
    if (index >= 0) {
      cursor = index + hit.text.length;
    }
    if (!hit.superscript || !/^\d+$/.test(hit.text) || index < 0) {
      flush();
      continue;
    }
    if (pending.length > 0) {
      const prev = pending[pending.length - 1];
      if (index !== prev.index + prev.text.length) {
        flush();
      }
    }
    pending.push({ text: hit.text, index });
  }
  flush();
  return runs;
}

/**
 * Four-digit parenthetical numbers in the year range are dates in citations,
 * not footnote references. Bracketed reference keys are handled separately:
 * a year immediately followed by a volume/page number is a law-report citation
 * (see isYearLedCitationNumber), while "[2020] See ..." stays reviewable.
 */
export function isPlausibleParentheticalMarker(value: number): boolean {
  return value < 1000 || value > 2999;
}

/**
 * Block starters. The loose forms (single-space bare numbers and "(5) See...")
 * are enabled only after a separator or for a user-selected area, where the
 * note region is already constrained. Without that constraint they would turn
 * ordinary numbered prose into note blocks.
 */
export function blockStarters(loose: boolean): RegExp[] {
  const starters = [
    /^\s*\[(\d+)\]\s+(.+)$/,
    /^\s*(\d+)[.)]\s+(.+)$/,
    /^\s*(\d+)\s{2,}(.+)$/,
  ];
  if (loose) {
    starters.push(/^\s*(\d+)\s+(.+)$/, /^\s*\((\d+)\)\s+(.+)$/);
  }
  return starters;
}

/**
 * A year-like number immediately followed by a number is a citation, not a
 * footnote label: "[2020] 15 NWLR (Pt. 1721) 123" is a law report, while
 * "[2020] See ..." can be a legitimate year-keyed note.
 */
export function isYearLedCitationNumber(value: number, remainder: string): boolean {
  return value >= 1900 && value <= 2099 && /^\d/.test(remainder.trim());
}

/**
 * Conservative continuation boundary: a complete-looking note followed by a
 * paragraph that starts a new uppercase sentence is usually body text, not a
 * continuation. Under-merging leaves visible text in the body (recoverable);
 * over-merging deletes it with the note on conversion (destructive).
 */
export function shouldMergeContinuation(blockText: string, nextText: string): boolean {
  const trimmed = nextText.trim();
  if (trimmed === "") {
    return false;
  }
  const blockComplete = /[.!?\]\)]$/.test(blockText.trim());
  const startsUpper = /^[A-Z]/.test(trimmed);
  return !(blockComplete && startsUpper);
}

function pushMarker(
  markers: FootnoteMarker[],
  texts: string[],
  cursors: Map<string, number>,
  paragraphIndex: number,
  number: number,
  pattern: MarkerPattern,
  locatedText: string,
  spanLength: number
): void {
  const text = texts[paragraphIndex];
  const key = `${paragraphIndex}:${pattern}`;
  const cursor = cursors.get(key) ?? 0;
  let idx = text.indexOf(locatedText, cursor);
  if (idx < 0) {
    idx = text.indexOf(locatedText);
  }
  if (idx < 0) {
    return;
  }
  cursors.set(key, idx + spanLength);
  markers.push({
    number,
    pattern,
    paragraphIndex,
    contextBefore: text.substring(Math.max(0, idx - CONTEXT_CHARS), idx),
    contextAfter: text.substring(idx + spanLength, idx + spanLength + CONTEXT_CHARS),
  });
}

export async function scanDocument(): Promise<{ data?: ScanData; error?: string }> {
  const scanStartTime = Date.now();
  // Step-labeled phases: any failure surfaces WHICH step failed (not just the
  // Office error), so the banner pinpoints the cause on the user's build.
  const step = async <T>(name: string, fn: () => Promise<T>): Promise<T> => {
    try {
      return await fn();
    } catch (err) {
      throw new Error(`scan [${name}]: ${err instanceof Error ? err.message : String(err)}`);
    }
  };
  return safeWordRun(async (context) => {
    const body = context.document.body;

    const notes = body.footnotes;
    notes.load("items");
    const paras = body.paragraphs;
    paras.load("text, style, firstLineIndent, leftIndent");
    await step("load paragraphs", () => context.sync());

    const existingFootnotes = notes.items.length;
    const texts = paras.items.map((p) => p.text);
    const count = paras.items.length;

    // Stress-test lesson: body content (numbered headings, native-list items,
    // table cells) must never become footnote blocks. Batch the membership
    // checks with the marker searches below. Font sizes feed the Tier C
    // formatting signal (notes are often set smaller than body text).
    const listItems = paras.items.map((p) => {
      const li = p.listItemOrNullObject;
      context.load(li);
      return li;
    });
    const parentTables = paras.items.map((p) => {
      const t = p.parentTableOrNullObject;
      context.load(t);
      return t;
    });
    const fonts = paras.items.map((p) => {
      const f = p.font;
      f.load();
      return f;
    });

    // Appendix J: citation systems feed certainty (dense paragraphs are
    // citation lists/bibliographies, not footnote blocks) and consistency.
    const citation = detectCitationSystems(texts);
    const denseSet = new Set(citation.listDense);

    interface Job {
      index: number;
      pattern: MarkerPattern;
      results: Word.RangeCollection;
    }
    const jobs: Job[] = [];
    for (let i = 0; i < count; i++) {
      const para = paras.items[i];
      const sup = para.search("[0-9]@", { matchWildcards: true });
      // Whole-object font load (canonical collection pattern — nav-path
      // loads like "font/superscript" are unreliable across builds).
      sup.load("text, font");
      jobs.push({ index: i, pattern: "superscript", results: sup });
      const br = para.search("\\[[0-9]@\\]", { matchWildcards: true });
      br.load("text");
      jobs.push({ index: i, pattern: "bracketed", results: br });
      const par = para.search("\\([0-9]@\\)", { matchWildcards: true });
      par.load("text");
      jobs.push({ index: i, pattern: "parenthetical", results: par });
    }
    await step("marker searches", () => context.sync());

    const markers: FootnoteMarker[] = [];
    const cursors = new Map<string, number>();

    for (const job of jobs) {
      if (job.pattern === "superscript") {
        const text = texts[job.index];
        const runs = groupSuperscriptDigits(
          job.results.items.map((hit) => ({
            text: hit.text,
            superscript: hit.font.superscript === true,
          })),
          text
        );
        for (const run of runs) {
          markers.push({
            number: run.number,
            pattern: "superscript",
            paragraphIndex: job.index,
            contextBefore: text.substring(Math.max(0, run.index - CONTEXT_CHARS), run.index),
            contextAfter: text.substring(
              run.index + run.text.length,
              run.index + run.text.length + CONTEXT_CHARS
            ),
          });
        }
      } else {
        const text = texts[job.index];
        let searchFrom = 0;
        for (const hit of job.results.items) {
          const idx = text.indexOf(hit.text, searchFrom);
          if (idx >= 0) {
            searchFrom = idx + hit.text.length;
          }
          const digits = hit.text.replace(/^\D+/, "").replace(/\D+$/, "");
          if (!/^\d+$/.test(digits)) {
            continue;
          }
          const number = parseInt(digits, 10);
          if (job.pattern === "parenthetical" && !isPlausibleParentheticalMarker(number)) {
            continue;
          }
          if (
            job.pattern === "bracketed" &&
            idx >= 0 &&
            isYearLedCitationNumber(number, text.substring(idx + hit.text.length))
          ) {
            continue;
          }
          pushMarker(
            markers, texts, cursors, job.index, number,
            job.pattern, hit.text, hit.text.length
          );
        }
      }
    }

    let separatorFound = false;
    let separatorIndex = -1;
    for (let i = 0; i < count; i++) {
      if (/^[-_]{3,}$/.test(texts[i].trim())) {
        separatorFound = true;
        separatorIndex = i;
        break;
      }
    }

    const blocks: FootnoteBlock[] = [];
    const starters = blockStarters(separatorFound);
    // Hygiene gate: headings, native-list items, and table cells are body
    // content, never footnote blocks. Non-hygienic paragraphs also break
    // continuation chains so headings cannot merge into a previous block.
    const hygienic = (i: number): boolean => {
      if (/^heading/i.test(String(paras.items[i].style))) {
        return false;
      }
      if (!listItems[i].isNullObject) {
        return false;
      }
      if (!parentTables[i].isNullObject) {
        return false;
      }
      return true;
    };
    // §4 boundary rule: a long, unmarked, citation-free paragraph after a
    // multi-note cluster usually ENDS the cluster — do not merge it. Length is
    // one input among several, never the sole decision: the cutoff is the max
    // of 400 chars and 3x the median of the current cluster's note lengths.
    const clusterThreshold = (lengths: number[]): number => {
      if (lengths.length < 2) {
        return 400;
      }
      const sorted = [...lengths].sort((a, b) => a - b);
      return Math.max(400, 3 * sorted[Math.floor(sorted.length / 2)]);
    };
    const isLongProse = (t: string, threshold: number): boolean =>
      t.length > threshold && detectReferenceSignals(t).score === 0;
    let lastBlockIdx = -2;
    let numberedStarts = 0;
    let clusterLengths: number[] = [];
    for (let i = 0; i < count; i++) {
      if (separatorFound && i <= separatorIndex) {
        continue;
      }
      const t = texts[i];
      let m: RegExpMatchArray | null = null;
      if (hygienic(i)) {
        for (const re of starters) {
          m = t.match(re);
          if (m) {
            break;
          }
        }
      }
      if (m) {
        const label = parseInt(m[1], 10);
        if (isYearLedCitationNumber(label, m[2])) {
          // A year-led citation ends any note cluster; never merge the next
          // paragraph into the previous note across it.
          lastBlockIdx = -2;
          clusterLengths = [];
          continue;
        }
        if (i - lastBlockIdx > 1) {
          clusterLengths = [];
        }
        const blockText = m[2].trim();
        blocks.push({
          number: label,
          text: blockText,
          paragraphIndex: i,
          span: 1,
          citationDense: denseSet.has(i),
          referenceSignals: detectReferenceSignals(blockText).score > 0,
        });
        lastBlockIdx = i;
        numberedStarts++;
        clusterLengths.push(blockText.length);
      } else if (
        t.trim() !== "" &&
        lastBlockIdx === i - 1 &&
        hygienic(i) &&
        shouldMergeContinuation(blocks[blocks.length - 1].text, t) &&
        !(numberedStarts >= 2 && isLongProse(t.trim(), clusterThreshold(clusterLengths)))
      ) {
        blocks[blocks.length - 1].text += ` ${t.trim()}`;
        blocks[blocks.length - 1].span = (blocks[blocks.length - 1].span ?? 1) + 1;
        lastBlockIdx = i;
        clusterLengths.push(t.trim().length);
      }
    }

    // Structural heuristic: a footnote is rarely followed by a large body
    // paragraph — except on single-footnote pages, where the rule is skipped.
    // Same calibrated cutoff over all block lengths.
    const globalThreshold = clusterThreshold(blocks.map((b) => b.text.length));
    if (blocks.length > 1) {
      for (const block of blocks) {
        if (block.paragraphIndex < 0) {
          continue;
        }
        const next = texts[block.paragraphIndex + 1];
        block.followedByLarge = next !== undefined && next.length > globalThreshold;
      }
    }
    // Recompute signals on final (continuation-merged) text.
    for (const block of blocks) {
      block.referenceSignals = detectReferenceSignals(block.text).score > 0;
    }

    // Appendix J §1/§6: separate block assessment. Provisional weights
    // (EVIDENCE_MODEL v1, see matcher.ts); scores are review tiers, not
    // probabilities. Formatting signals: notes often run smaller than body
    // text or carry hanging indents.
    const sizes = fonts
      .map((f) => f.size)
      .filter((s): s is number => typeof s === "number");
    const medianSize =
      sizes.length > 0 ? [...sizes].sort((a, b) => a - b)[Math.floor(sizes.length / 2)] : 0;
    const headings: { index: number; text: string }[] = [];
    for (let i = 0; i < count; i++) {
      if (/^heading/i.test(String(paras.items[i].style))) {
        headings.push({ index: i, text: texts[i] });
      }
    }
    const biblioHeadingAbove = (paraIndex: number): string | null => {
      for (const h of headings) {
        if (
          h.index < paraIndex &&
          paraIndex - h.index <= 3 &&
          /references|bibliography|works cited/i.test(h.text)
        ) {
          return h.text.trim().substring(0, 60);
        }
      }
      return null;
    };
    blocks.forEach((block, bi) => {
      const sig = detectReferenceSignals(block.text);
      const shorthand = detectAcademicShorthand(block.text);
      let score = 50;
      const contradictions: string[] = [];
      const prev = bi > 0 ? blocks[bi - 1] : null;
      if (prev !== null && prev.number === block.number - 1) {
        score += 20; // Tier A: sequential run membership
      }
      if (separatorFound && block.paragraphIndex > separatorIndex) {
        score += 10; // Tier C: plausible note region
      }
      if (sig.score >= 2) {
        score += 15; // Tier B: citation combinations (never sufficient alone)
      } else if (sig.score === 1) {
        score += 5;
      }
      if (sig.hasIbid) {
        score += 10; // Tier B: short-form reference chain
      }
      const size = block.paragraphIndex >= 0 ? fonts[block.paragraphIndex].size : null;
      if (typeof size === "number" && medianSize > 0 && size < medianSize - 0.5) {
        score += 5; // Tier C: smaller than body text
      }
      if (block.paragraphIndex >= 0) {
        const para = paras.items[block.paragraphIndex];
        if (para.firstLineIndent < 0 && para.leftIndent > 0) {
          score += 5; // Tier C: hanging indent
        }
      }
      const biblio = block.paragraphIndex >= 0 ? biblioHeadingAbove(block.paragraphIndex) : null;
      if (biblio !== null) {
        contradictions.push(`bibliography: under "${biblio}" heading`);
      }
      block.blockLikelihood = Math.max(0, Math.min(100, score));
      block.citationLikelihood = Math.min(
        100,
        sig.systems.length * 25 + shorthand.length * 10 + (sig.hasYear ? 5 : 0) + (sig.hasIbid ? 10 : 0)
      );
      block.contradictions = contradictions;
      // Long explanatory notes are allowed; flag possible prose-merge for review
      // (merge candidate: body marker mid-paragraph + citation tail). Never
      // auto-split; the split offset is a review proposal only.
      const merge =
        block.paragraphIndex >= 0 ? detectMergeCandidate(texts[block.paragraphIndex]) : { suspect: false, splitAt: -1 };
      block.mergedSuspect = block.text.length > 1000 || merge.suspect;
      if (merge.suspect) {
        block.mergedSplitAt = merge.splitAt;
        contradictions.push("possible body/note merge — review before converting");
      }
      block.boundaryUncertain = block.followedByLarge === true;
    });

    // Note-area hygiene: a bracketed or parenthetical number that begins a
    // detected block is the note's own label, not a body reference. Without
    // this, "[4] See ..." in the note area becomes a second marker 4 and can
    // be converted back into a footnote inside the note text.
    const bodyMarkers = excludeMarkersInBlocks(markers, blocks);
    // Mixed native+flattened (§6 rule): drop evidence-gated native leading run.
    // (Applied here so every downstream consumer sees consistent markers.)
    return {
      markers: excludeNativeLeadingMarkers(bodyMarkers, existingFootnotes),
      blocks,
      separatorFound,
      separatorIndex,
      scanStartTime,
      existingFootnotes,
      citationSystems: citation.systems,
    };
  });
}

/**
 * Manual block-area override (Appendix J): when auto-detection confidence is
 * low, the user highlights the footnote block region and this parses the
 * selected paragraphs as blocks (no separator needed). paragraphIndex is -1
 * (unknown in body order) — matching is by number, conversion re-locates by
 * text, so the flow still holds; confidence stays review-grade by design.
 */
export async function scanSelectionBlocks(): Promise<{
  data?: FootnoteBlock[];
  error?: string;
}> {
  return safeWordRun(async (context) => {
    const paragraphs = context.document.getSelection().paragraphs;
    paragraphs.load("text");
    await context.sync();
    if (paragraphs.items.length === 0) {
      throw new Error("No text selected. Select the footnote block first.");
    }
    const blocks: FootnoteBlock[] = [];
    const starters = blockStarters(true);
    let prevContinues = false;
    paragraphs.items.forEach((para) => {
      const t = para.text;
      let m: RegExpMatchArray | null = null;
      for (const re of starters) {
        m = t.match(re);
        if (m) {
          break;
        }
      }
      if (m) {
        blocks.push({
          number: parseInt(m[1], 10),
          text: m[2].trim(),
          paragraphIndex: -1,
          span: 1,
          citationDense: false,
        });
        prevContinues = true;
      } else if (t.trim() !== "" && blocks.length > 0 && prevContinues) {
        blocks[blocks.length - 1].text += ` ${t.trim()}`;
        blocks[blocks.length - 1].span = (blocks[blocks.length - 1].span ?? 1) + 1;
        prevContinues = true;
      } else {
        prevContinues = false;
      }
    });
    // Manual area narrows the domain but certifies nothing: re-score the
    // selection, propose the last block as the uncertain boundary, and keep
    // review-grade confidence (matcher caps apply normally).
    blocks.forEach((block, bi) => {
      const sig = detectReferenceSignals(block.text);
      block.referenceSignals = sig.score > 0;
      block.blockLikelihood = 50 + Math.min(20, sig.score * 5);
      block.citationLikelihood = Math.min(100, sig.systems.length * 25);
      block.contradictions = [];
      block.mergedSuspect = block.text.length > 1000;
      block.boundaryUncertain = bi === blocks.length - 1;
    });
    if (blocks.length > 0) {
      blocks[blocks.length - 1].contradictions = [
        ...(blocks[blocks.length - 1].contradictions ?? []),
        "manual area: end boundary unverified — adjust selection if the last note runs on",
      ];
    }
    return blocks;
  });
}
