/* global Office */

/* Ribbon commands: quick non-destructive actions run directly;
 * destructive whole-document actions route through a confirm dialog.
 * Every command that changes content reports a compact result dialog with
 * feature name, counts, and (where Word exposes it) the affected page span.
 * Selection commands stay silent: the selection itself is the feedback. */

import { fieldCodesToText, lineBreaksToParagraphMarks, listToText, paragraphMarksToLineBreaks } from "../formatting/convert";
import { removeEmptyParagraphs } from "../formatting/paragraph";
import { BUILTIN_PROFILES, applyProfile } from "../formatting/profiles";
import { removeAllBreaks, removeBookmarks, removeColumnBreaks, removeComments, removeContentControls, removeDropCap, removeEmptyLines, removeEmptyTableColumns, removeEmptyTableRows, removeExtraDocumentSpacing, removeFrames, removeHiddenText, removeHorizontalLines, removeHyperlinks, removePageBreaks, removePictures, removeSectionBreaks, removeTables, removeTextBoxes, tabToSpace } from "../formatting/removal";
import { selectEmptyParagraphs, selectHeadings, selectPictures, selectShortParagraphs, selectTables } from "../formatting/select";
import { resizeImages } from "../formatting/tables";
import { collapseMultipleSpaces, superscriptOrdinals } from "../formatting/text";
import { convertEndnoteToText, removeEndnotes, removeFootnotes } from "../footnotes/notes";
import { feedbackMessage, readActionStats, type ActionStats } from "../shared/feedback";

function formatCollapseBtn(event: Office.AddinCommands.Event): void {
  reportAndRun(event, "Collapse Spaces", () => collapseMultipleSpaces());
}

Office.actions.associate("formatCollapseBtn", formatCollapseBtn);

function formatOrdinalsBtn(event: Office.AddinCommands.Event): void {
  reportAndRun(event, "Ordinals", () => superscriptOrdinals("selection"));
}

Office.actions.associate("formatOrdinalsBtn", formatOrdinalsBtn);

function formatLfToPmBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Line Breaks to Paragraphs", "Manual line breaks to paragraph marks.", () => lineBreaksToParagraphMarks());
}

Office.actions.associate("formatLfToPmBtn", formatLfToPmBtn);

function formatPmToLfBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Paragraph Marks to Line Breaks", "Paragraph marks to manual line breaks.", () => paragraphMarksToLineBreaks());
}

Office.actions.associate("formatPmToLfBtn", formatPmToLfBtn);

function formatFieldTextBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Fields to Text", "Field codes to plain text.", () => fieldCodesToText());
}

Office.actions.associate("formatFieldTextBtn", formatFieldTextBtn);

function formatListTextBtn(event: Office.AddinCommands.Event): void {
  reportAndRun(event, "Lists to Text", () => listToText());
}

Office.actions.associate("formatListTextBtn", formatListTextBtn);

function cleanupEmptyParasBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Empty Paragraphs", "Remove empty paragraphs.", () => removeEmptyParagraphs());
}

Office.actions.associate("cleanupEmptyParasBtn", cleanupEmptyParasBtn);

function cleanupTabsSpacesBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Tabs to Spaces", "Convert tabs to spaces.", () => tabToSpace());
}

Office.actions.associate("cleanupTabsSpacesBtn", cleanupTabsSpacesBtn);

function cleanupEmptyLinesBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Empty Lines", "Collapse repeated manual line breaks.", () => removeEmptyLines());
}

Office.actions.associate("cleanupEmptyLinesBtn", cleanupEmptyLinesBtn);

function cleanupHorizLinesBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Horizontal Lines", "Remove horizontal line paragraphs.", () => removeHorizontalLines());
}

Office.actions.associate("cleanupHorizLinesBtn", cleanupHorizLinesBtn);

function cleanupExtraSpacingBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Extra Spacing", "Clamp spacing above 12pt to 6pt.", () => removeExtraDocumentSpacing());
}

Office.actions.associate("cleanupExtraSpacingBtn", cleanupExtraSpacingBtn);

function cleanupHiddenBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Hidden Text", "Delete hidden text.", () => removeHiddenText());
}

Office.actions.associate("cleanupHiddenBtn", cleanupHiddenBtn);

function cleanupDropCapsBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Drop Caps", "Remove drop caps.", () => removeDropCap());
}

Office.actions.associate("cleanupDropCapsBtn", cleanupDropCapsBtn);

function cleanupFramesBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Frames", "Remove frames.", () => removeFrames());
}

Office.actions.associate("cleanupFramesBtn", cleanupFramesBtn);

function breaksPageBreaksBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Page Breaks", "Remove all page breaks.", () => removePageBreaks());
}

Office.actions.associate("breaksPageBreaksBtn", breaksPageBreaksBtn);

function breaksColumnBreaksBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Column Breaks", "Remove all column breaks.", () => removeColumnBreaks());
}

Office.actions.associate("breaksColumnBreaksBtn", breaksColumnBreaksBtn);

function breaksSectionBreaksBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Section Breaks", "Remove section breaks (sections merge).", () => removeSectionBreaks());
}

Office.actions.associate("breaksSectionBreaksBtn", breaksSectionBreaksBtn);

function breaksAllBreaksBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "All Breaks", "Remove all breaks.", () => removeAllBreaks());
}

Office.actions.associate("breaksAllBreaksBtn", breaksAllBreaksBtn);

function tablesRemoveTablesBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Remove Tables", "Delete all tables and content.", () => removeTables());
}

Office.actions.associate("tablesRemoveTablesBtn", tablesRemoveTablesBtn);

function tablesEmptyRowsBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Empty Table Rows", "Delete wholly-empty table rows.", () => removeEmptyTableRows());
}

Office.actions.associate("tablesEmptyRowsBtn", tablesEmptyRowsBtn);

function tablesEmptyColsBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Empty Table Columns", "Delete wholly-empty table columns.", () => removeEmptyTableColumns());
}

Office.actions.associate("tablesEmptyColsBtn", tablesEmptyColsBtn);

function tablesPicturesBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Pictures", "Delete all pictures.", () => removePictures());
}

Office.actions.associate("tablesPicturesBtn", tablesPicturesBtn);

function tablesTextBoxesBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Text Boxes", "Delete text boxes and content.", () => removeTextBoxes());
}

Office.actions.associate("tablesTextBoxesBtn", tablesTextBoxesBtn);

function tablesControlsBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Content Controls", "Remove content controls, keep text.", () => removeContentControls());
}

Office.actions.associate("tablesControlsBtn", tablesControlsBtn);

function tablesResize50Btn(event: Office.AddinCommands.Event): void {
  reportAndRun(event, "Images 50%", () => resizeImages(50));
}

Office.actions.associate("tablesResize50Btn", tablesResize50Btn);

function tablesResize100Btn(event: Office.AddinCommands.Event): void {
  reportAndRun(event, "Images 100%", () => resizeImages(100));
}

Office.actions.associate("tablesResize100Btn", tablesResize100Btn);

function tablesResize150Btn(event: Office.AddinCommands.Event): void {
  reportAndRun(event, "Images 150%", () => resizeImages(150));
}

Office.actions.associate("tablesResize150Btn", tablesResize150Btn);

function referencesCommentsBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Comments", "Delete all comments.", () => removeComments());
}

Office.actions.associate("referencesCommentsBtn", referencesCommentsBtn);

function referencesHyperlinksBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Hyperlinks", "Remove hyperlinks, keep text.", () => removeHyperlinks());
}

Office.actions.associate("referencesHyperlinksBtn", referencesHyperlinksBtn);

function referencesBookmarksBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Bookmarks", "Delete all bookmarks.", () => removeBookmarks());
}

Office.actions.associate("referencesBookmarksBtn", referencesBookmarksBtn);

function profilesCourtBodyBtn(event: Office.AddinCommands.Event): void {
  reportAndRun(event, "Court Body Profile", () =>
    applyProfile(BUILTIN_PROFILES.find((p) => p.id === "court-body-1")!, "selection")
  );
}

Office.actions.associate("profilesCourtBodyBtn", profilesCourtBodyBtn);

function profilesCourtHeadingBtn(event: Office.AddinCommands.Event): void {
  reportAndRun(event, "Court Heading Profile", () =>
    applyProfile(BUILTIN_PROFILES.find((p) => p.id === "court-heading-1")!, "selection")
  );
}

Office.actions.associate("profilesCourtHeadingBtn", profilesCourtHeadingBtn);

function profilesSingleResetBtn(event: Office.AddinCommands.Event): void {
  reportAndRun(event, "Single Space Reset", () =>
    applyProfile(BUILTIN_PROFILES.find((p) => p.id === "single-space-reset-1")!, "selection")
  );
}

Office.actions.associate("profilesSingleResetBtn", profilesSingleResetBtn);

function selectTablesBtn(event: Office.AddinCommands.Event): void {
  void complete(event, selectTables());
}

Office.actions.associate("selectTablesBtn", selectTablesBtn);

function selectEmptyParasBtn(event: Office.AddinCommands.Event): void {
  void complete(event, selectEmptyParagraphs());
}

Office.actions.associate("selectEmptyParasBtn", selectEmptyParasBtn);

function selectHeadingsBtn(event: Office.AddinCommands.Event): void {
  void complete(event, selectHeadings());
}

Office.actions.associate("selectHeadingsBtn", selectHeadingsBtn);

function selectShortParasBtn(event: Office.AddinCommands.Event): void {
  void complete(event, selectShortParagraphs());
}

Office.actions.associate("selectShortParasBtn", selectShortParasBtn);

function selectPicturesBtn(event: Office.AddinCommands.Event): void {
  void complete(event, selectPictures());
}

Office.actions.associate("selectPicturesBtn", selectPicturesBtn);

function footnotesRemoveBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Remove Footnotes", "Remove ALL genuine footnotes in the document?", () => removeFootnotes());
}

function footnotesEndnotesBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Remove Endnotes", "Remove ALL genuine endnotes in the document?", () => removeEndnotes());
}

function footnotesEndToTextBtn(event: Office.AddinCommands.Event): void {
  confirmAndRun(event, "Endnotes to Text", "Convert ALL endnotes to plain text at the document end?", () => convertEndnoteToText());
}

Office.actions.associate("footnotesRemoveBtn", footnotesRemoveBtn);
Office.actions.associate("footnotesEndnotesBtn", footnotesEndnotesBtn);
Office.actions.associate("footnotesEndToTextBtn", footnotesEndToTextBtn);

/** Headless helper for selection commands: the selection is the feedback. */
async function complete(event: Office.AddinCommands.Event, op: Promise<unknown>): Promise<void> {
  try {
    await op;
  } catch {
    // Selection commands stay silent by design.
  } finally {
    event.completed();
  }
}

function isErrorResult(value: unknown): value is { error: string } {
  if (!value || typeof value !== "object" || !("error" in value)) {
    return false;
  }
  const error = (value as { error?: unknown }).error;
  return typeof error === "string" && error.length > 0;
}

function resultDialogUrl(feature: string, message: string, failed: boolean): string {
  const params = new URLSearchParams();
  params.set("mode", "result");
  params.set("error", failed ? "true" : "false");
  params.set("title", feature);
  params.set("message", message);
  return "https://localhost:3000/confirm-dialog.html?" + params.toString();
}

function showResult(
  event: Office.AddinCommands.Event,
  feature: string,
  message: string,
  failed: boolean
): void {
  const url = resultDialogUrl(feature, message, failed);
  Office.context.ui.displayDialogAsync(url, { height: 22, width: 24 }, (result) => {
    if (result.status !== Office.AsyncResultStatus.Succeeded) {
      event.completed();
      return;
    }
    const dialog = result.value;
    let acknowledged = false;
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, () => {
      acknowledged = true;
      dialog.close();
      event.completed();
    });
    dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
      if (!acknowledged) event.completed();
    });
  });
}

async function runAndReport(
  event: Office.AddinCommands.Event,
  feature: string,
  op: () => Promise<unknown>
): Promise<void> {
  let failed = false;
  let message = "";
  let stats: ActionStats | null = null;
  try {
    const result = await op();
    if (isErrorResult(result)) {
      failed = true;
      message = result.error;
    } else {
      stats = readActionStats(result);
      message = feedbackMessage(stats);
    }
  } catch (err) {
    failed = true;
    message = err instanceof Error ? err.message : String(err);
  }
  showResult(event, feature, message, failed);
}

function reportAndRun(
  event: Office.AddinCommands.Event,
  feature: string,
  op: () => Promise<unknown>
): void {
  void runAndReport(event, feature, op);
}

function confirmAndRun(
  event: Office.AddinCommands.Event,
  feature: string,
  message: string,
  op: () => Promise<unknown>
): void {
  const params = new URLSearchParams({ message, title: feature });
  const url = "https://localhost:3000/confirm-dialog.html?" + params.toString();
  Office.context.ui.displayDialogAsync(url, { height: 26, width: 24 }, (result) => {
    if (result.status !== Office.AsyncResultStatus.Succeeded) {
      event.completed();
      return;
    }
    const dialog = result.value;
    let confirmationReplied = false;
    dialog.addEventHandler(Office.EventType.DialogMessageReceived, (arg: { message?: unknown; error?: unknown }) => {
      confirmationReplied = true;
      dialog.close();
      if (arg.message === "confirm") {
        void runAndReport(event, feature, op);
      } else {
        event.completed();
      }
    });
    dialog.addEventHandler(Office.EventType.DialogEventReceived, () => {
      if (!confirmationReplied) event.completed();
    });
  });
}

Office.onReady(() => {
  // Commands function file loaded.
});
