/**
 * feedback.ts - normalize ribbon-command results for the result dialog.
 * Pure module (no Office.js) so the counts and wording are unit-tested.
 */

export interface ActionStats {
  found?: number;
  changed?: number;
  skipped?: number;
  corrected?: number;
  pages?: string;
}

function toCount(value: unknown): number | undefined {
  return typeof value === "number" && Number.isFinite(value) ? value : undefined;
}

/**
 * Accepts the shapes the formatting/footnote modules already return:
 * a bare number, { data: <number | object> }, or { changed, skipped, ... }.
 */
export function readActionStats(value: unknown): ActionStats | null {
  if (typeof value === "number") {
    return { changed: value };
  }
  if (!value || typeof value !== "object") {
    return null;
  }
  const record = value as Record<string, unknown>;
  if ("data" in record) {
    return readActionStats(record.data);
  }
  const stats: ActionStats = {};
  const changed = toCount(record.changed) ?? toCount(record.converted);
  if (changed !== undefined) {
    stats.changed = changed;
  }
  const found = toCount(record.found) ?? toCount(record.total);
  if (found !== undefined) {
    stats.found = found;
  }
  const skipped = toCount(record.skipped);
  if (skipped !== undefined) {
    stats.skipped = skipped;
  }
  const corrected = toCount(record.corrected);
  if (corrected !== undefined) {
    stats.corrected = corrected;
  }
  if (typeof record.pages === "string" && record.pages.length > 0) {
    stats.pages = record.pages;
  }
  return Object.keys(stats).length > 0 ? stats : null;
}

export function feedbackMessage(stats: ActionStats | null): string {
  if (!stats) {
    return "Finished.";
  }
  const changed = stats.changed ?? 0;
  const found = stats.found;
  const skipped = stats.skipped ?? 0;
  const corrected = stats.corrected ?? 0;
  let message: string;
  if (found !== undefined) {
    if (found === 0) {
      message = "No matching content found.";
    } else if (changed === 0 && skipped === 0) {
      message = `${found} found; nothing needed changing.`;
    } else {
      message = `${found} found; ${changed} changed.`;
    }
  } else if (changed === 0) {
    message = "No matching content found.";
  } else {
    message = `${changed} change${changed === 1 ? "" : "s"} applied.`;
  }
  if (skipped > 0) {
    message += ` ${skipped} skipped.`;
  }
  if (corrected > 0) {
    message += ` ${corrected} invalid ordinal suffix${corrected === 1 ? "" : "es"} corrected.`;
  }
  if (stats.pages) {
    message += ` Pages ${stats.pages}.`;
  }
  return message;
}
