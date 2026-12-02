import React, { useState } from "react";
import {
  Badge,
  Button,
  Checkbox,
  Spinner,
} from "@fluentui/react-components";
import {
  ArrowSyncRegular,
  BookRegular,
  CheckmarkCircleRegular,
  DeleteRegular,
  DocumentTextRegular,
  SearchRegular,
  WarningRegular,
} from "@fluentui/react-icons";
import { scanDocument, scanSelectionBlocks } from "../../footnotes/scanner";
import { buildScanResult } from "../../footnotes/matcher";
import { convertAcceptedMatches } from "../../footnotes/converter";
import {
  convertEndnoteToText,
  removeEndnotes,
  removeFootnotes,
} from "../../footnotes/notes";
import { ConversionResult, FootnoteMatch, ScanResult } from "../../shared/types";
import { useConfirm } from "./shared/ConfirmDialog";

export interface FootnotePanelProps {
  setError: (e: string | null) => void;
  notify: (title: string) => void;
}

function confidenceColor(
  conf: FootnoteMatch["confidence"]
): "success" | "warning" | "danger" {
  switch (conf) {
    case "high":
      return "success";
    case "medium":
      return "warning";
    case "low":
      return "danger";
  }
}

function confidenceLabel(conf: FootnoteMatch["confidence"]): string {
  return conf.charAt(0).toUpperCase() + conf.slice(1);
}

function truncate(text: string, max: number): string {
  return text.length > max ? `${text.substring(0, max)}…` : text;
}

export function FootnotePanel({
  setError,
  notify,
}: FootnotePanelProps): React.JSX.Element {
  const [scanResult, setScanResult] = useState<ScanResult | null>(null);
  const [scanning, setScanning] = useState(false);
  const [converting, setConverting] = useState(false);
  const [conversionResult, setConversionResult] = useState<ConversionResult | null>(null);
  const [matches, setMatches] = useState<FootnoteMatch[]>([]);

  function resetAll(): void {
    setScanResult(null);
    setMatches([]);
    setConversionResult(null);
  }

  async function handleScan(): Promise<void> {
    setScanning(true);
    setError(null);
    try {
      const raw = await scanDocument();
      if (raw.error || !raw.data) {
        setError(raw.error ?? "Scan failed.");
      } else {
        const d = raw.data;
        const sr = buildScanResult(
          d.markers,
          d.blocks,
          d.separatorFound,
          d.separatorIndex,
          d.scanStartTime,
          d.existingFootnotes,
          d.citationSystems
        );
        setScanResult(sr);
        setMatches(sr.matches);
        setConversionResult(null);
      }
    } finally {
      setScanning(false);
    }
  }

  async function handleConvert(): Promise<void> {
    if (!scanResult) {
      return;
    }
    setConverting(true);
    setError(null);
    try {
      const sr: ScanResult = { ...scanResult, matches };
      const result = await convertAcceptedMatches(sr);
      if (result.error || !result.data) {
        setError(result.error ?? "Conversion failed.");
      } else {
        setConversionResult(result.data);
      }
    } finally {
      setConverting(false);
    }
  }

  // Appendix J manual override: user highlights the footnote block area when
  // auto-detection confidence is low; blocks are re-parsed from the selection
  // and re-matched against the already-scanned markers.
  async function handleUseSelectionAsBlocks(): Promise<void> {
    if (!scanResult) {
      return;
    }
    setError(null);
    const raw = await scanSelectionBlocks();
    if (raw.error || !raw.data) {
      setError(raw.error ?? "Block scan failed.");
      return;
    }
    if (raw.data.length === 0) {
      setError("No numbered footnote blocks found in the selection.");
      return;
    }
    const seen = new Set<string>();
    const markers = [
      ...scanResult.matches.map((m) => m.marker),
      ...scanResult.unmatchedMarkers,
    ].filter((m) => {
      const key = `${m.number}:${m.paragraphIndex}:${m.pattern}`;
      if (seen.has(key)) {
        return false;
      }
      seen.add(key);
      return true;
    });
    const sr = buildScanResult(
      markers,
      raw.data,
      false,
      -1,
      Date.now(),
      scanResult.existingFootnotes,
      scanResult.citationSystems
    );
    setScanResult(sr);
    setMatches(sr.matches);
  }

  function setAccepted(id: string, accepted: boolean): void {
    setMatches((prev) => prev.map((m) => (m.id === id ? { ...m, accepted } : m)));
  }

  function setAll(accepted: boolean): void {
    setMatches((prev) => prev.map((m) => ({ ...m, accepted })));
  }

  // Stage 3 - result
  if (conversionResult !== null) {
    return (
      <section className="pt-card pt-card--success">
        <div className="pt-success-hero">
          <span className="pt-success-icon">
            <CheckmarkCircleRegular />
          </span>
          <div>
            <h2>Conversion complete</h2>
            <p>
              {conversionResult.converted} footnote
              {conversionResult.converted === 1 ? "" : "s"} created from the
              approved matches.
            </p>
          </div>
        </div>

        <div className="pt-stat-grid">
          <div className="pt-stat pt-stat--success">
            <span className="pt-stat-value">{conversionResult.converted}</span>
            <span className="pt-stat-label">Converted</span>
          </div>
          <div
            className={`pt-stat ${
              conversionResult.failed > 0 ? "pt-stat--danger" : "pt-stat--neutral"
            }`}
          >
            <span className="pt-stat-value">{conversionResult.failed}</span>
            <span className="pt-stat-label">Failed</span>
          </div>
        </div>

        <p className="pt-note">
          One undo unit (Ctrl+Z) reverts the whole batch.
        </p>

        {conversionResult.insertions.length > 0 && (
          <div className="pt-subcard">
            <h3>Insertion log</h3>
            <ul className="pt-insert-list">
              {conversionResult.insertions.map((entry, i) => (
                <li key={i}>
                  <span className="pt-marker">#{entry.markerNumber}</span>
                  <span>
                    Note from paragraph {entry.blockParagraphIndex} → marker in
                    paragraph {entry.markerParagraphIndex}
                  </span>
                </li>
              ))}
            </ul>
          </div>
        )}

        {conversionResult.failed > 0 && (
          <div className="pt-subcard pt-subcard--danger">
            <h3>Needs attention</h3>
            <ul className="pt-error-list">
              {conversionResult.errors.map((e, i) => (
                <li key={i}>{e}</li>
              ))}
            </ul>
          </div>
        )}

        <Button
          appearance="primary"
          icon={<ArrowSyncRegular />}
          onClick={resetAll}
        >
          Scan Another Document
        </Button>
      </section>
    );
  }

  // Stage 2 - review
  if (scanResult !== null) {
    return (
      <div className="pt-stack">
        <section className="pt-card pt-card--footnotes">
          <div className="pt-section-head">
            <span className="pt-icon-chip pt-icon-chip--footnotes">
              <BookRegular />
            </span>
            <div>
              <h2>Review matches</h2>
              <p>
                Confirm each pairing before conversion. Unchecked matches stay
                untouched.
              </p>
            </div>
          </div>

          <div className="pt-stat-grid">
            <div className="pt-stat pt-stat--brand">
              <span className="pt-stat-value">{matches.length}</span>
              <span className="pt-stat-label">Matches</span>
            </div>
            <div className="pt-stat pt-stat--warning">
              <span className="pt-stat-value">
                {scanResult.unmatchedMarkers.length}
              </span>
              <span className="pt-stat-label">Unmatched</span>
            </div>
            <div className="pt-stat pt-stat--danger">
              <span className="pt-stat-value">
                {scanResult.orphanedBlocks.length}
              </span>
              <span className="pt-stat-label">Orphaned</span>
            </div>
            <div className="pt-stat pt-stat--neutral">
              <span className="pt-stat-value">
                {scanResult.existingFootnotes}
              </span>
              <span className="pt-stat-label">Existing notes</span>
            </div>
          </div>

          {scanResult.existingFootnotes > 0 && (
            <p className="pt-callout pt-callout--info">
              This document already has {scanResult.existingFootnotes} genuine
              footnote(s). They are left untouched.
            </p>
          )}

          {scanResult.citationSystems.length > 0 && (
            <p className="pt-callout pt-callout--info">
              Citation systems detected:{" "}
              {scanResult.citationSystems
                .map((c) => `${c.system} (${c.hits})`)
                .join(", ")}
              . Citation-dense blocks are capped at medium confidence.
              {scanResult.citationSystems.length > 1 &&
                " Mixed systems detected — verify citation consistency."}
            </p>
          )}

          {matches.length === 0 ? (
            <div className="pt-empty">
              <DocumentTextRegular />
              <h3>No convertible footnotes found</h3>
              <p>
                Try highlighting the footnote block area in the document, then
                scan again.
              </p>
              <div className="pt-actions">
                <Button
                  appearance="secondary"
                  onClick={() => void handleUseSelectionAsBlocks()}
                >
                  Use Selection as Footnote Area
                </Button>
                <Button
                  appearance="primary"
                  icon={<ArrowSyncRegular />}
                  onClick={resetAll}
                >
                  Scan Again
                </Button>
              </div>
            </div>
          ) : (
            <>
              <div className="pt-match-toolbar">
                <span className="pt-field-label">
                  {matches.filter((m) => m.accepted).length} of {matches.length}{" "}
                  included
                </span>
                <div className="pt-actions pt-actions--compact">
                  <Button size="small" onClick={() => setAll(true)}>
                    Accept all
                  </Button>
                  <Button size="small" onClick={() => setAll(false)}>
                    Reject all
                  </Button>
                </div>
              </div>

              <div className="pt-match-list">
                {matches.map((m) => {
                  const evidence = [
                    ...m.pairingEvidence,
                    ...m.contradictions.map((c) => `Against: ${c}`),
                    ...(m.block.boundaryUncertain
                      ? ["Boundary needs a closer look"]
                      : []),
                    ...(m.block.mergedSuspect
                      ? ["Possible prose merge — review"]
                      : []),
                  ];
                  return (
                    <article
                      key={m.id}
                      className={`pt-match ${
                        m.accepted ? "is-accepted" : "is-rejected"
                      }`}
                    >
                      <div className="pt-match-head">
                        <span className="pt-marker">#{m.marker.number}</span>
                        <Badge
                          appearance="filled"
                          color={confidenceColor(m.confidence)}
                          title={evidence.join(" | ")}
                        >
                          {confidenceLabel(m.confidence)}
                        </Badge>
                        <Checkbox
                          className="pt-match-check"
                          checked={m.accepted}
                          aria-label={`Include footnote ${m.marker.number}`}
                          onChange={(_, data) =>
                            setAccepted(m.id, data.checked === true)
                          }
                        />
                      </div>

                      <p className="pt-match-context">
                        {truncate(m.marker.contextBefore, 90)}
                        <mark>{m.marker.number}</mark>
                        {truncate(m.marker.contextAfter, 90)}
                      </p>

                      <div className="pt-match-note">
                        <span className="pt-match-note-label">Note</span>
                        <p>{truncate(m.block.text, 260)}</p>
                      </div>

                      {evidence.length > 0 && (
                        <details className="pt-evidence">
                          <summary>Why this match?</summary>
                          <ul>
                            {evidence.map((item, i) => (
                              <li key={i}>{item}</li>
                            ))}
                          </ul>
                        </details>
                      )}
                    </article>
                  );
                })}
              </div>

              {scanResult.unmatchedMarkers.length > 0 && (
                <div className="pt-callout pt-callout--warning">
                  <WarningRegular />
                  <div>
                    <p>
                      Unmatched markers:{" "}
                      {scanResult.unmatchedMarkers.map((m) => m.number).join(", ")}.
                      Highlight the note area and rescan if these should convert.
                    </p>
                    <Button
                      className="pt-callout-action"
                      appearance="secondary"
                      size="small"
                      onClick={() => void handleUseSelectionAsBlocks()}
                    >
                      Use Selection as Area
                    </Button>
                  </div>
                </div>
              )}
              {scanResult.orphanedBlocks.length > 0 && (
                <p className="pt-callout pt-callout--warning">
                  <WarningRegular />
                  Orphaned blocks:{" "}
                  {scanResult.orphanedBlocks.map((b) => b.number).join(", ")}.
                </p>
              )}

              <div className="pt-actionbar">
                <Button
                  appearance="secondary"
                  size="small"
                  icon={<ArrowSyncRegular />}
                  onClick={resetAll}
                >
                  Scan Again
                </Button>
                {converting ? (
                  <Spinner label="Converting footnotes…" />
                ) : (
                  <Button
                    appearance="primary"
                    size="small"
                    icon={<CheckmarkCircleRegular />}
                    onClick={() => void handleConvert()}
                  >
                    Convert Selected
                  </Button>
                )}
              </div>
            </>
          )}
        </section>

        <ManageNotes setError={setError} notify={notify} />
      </div>
    );
  }

  // Stage 1 - pre-scan
  return (
    <div className="pt-stack">
      <section className="pt-card pt-card--footnotes">
        <div className="pt-section-head">
          <span className="pt-icon-chip pt-icon-chip--footnotes">
            <BookRegular />
          </span>
          <div>
            <h2>Scan &amp; convert</h2>
            <p>
              Turn footnotes pasted inline from PDFs or conversion tools into
              genuine Word footnotes.
            </p>
          </div>
        </div>

        <ol className="pt-steps" aria-label="Footnote workflow">
          <li className="is-active">
            <span>1</span>Scan
          </li>
          <li>
            <span>2</span>Review
          </li>
          <li>
            <span>3</span>Convert
          </li>
        </ol>

        <ul className="pt-check-list">
          <li>Finds superscript, bracketed, and parenthetical markers.</li>
          <li>Pairs markers with numbered note blocks and scores confidence.</li>
          <li>Nothing changes until you approve the matches and convert.</li>
        </ul>

        {scanning ? (
          <Spinner label="Scanning document…" />
        ) : (
          <Button
            appearance="primary"
            icon={<SearchRegular />}
            onClick={() => void handleScan()}
          >
            Scan Document
          </Button>
        )}
      </section>

      <ManageNotes setError={setError} notify={notify} />
    </div>
  );
}

function ManageNotes({
  setError,
  notify,
}: {
  setError: (e: string | null) => void;
  notify: (title: string) => void;
}): React.JSX.Element {
  const { confirm, dialog } = useConfirm();

  async function runCount(
    op: Promise<{ data?: number; error?: string }>,
    noun: string
  ): Promise<void> {
    const result = await op;
    if (result.error) {
      setError(result.error);
    } else {
      notify(`${result.data ?? 0} ${noun}`);
    }
  }

  function confirmRun(
    message: string,
    options: { title: string; confirmLabel: string },
    op: () => Promise<{ data?: number; error?: string }>,
    noun: string
  ): void {
    void confirm(message, { ...options, tone: "danger" }).then((ok) => {
      if (ok) {
        void runCount(op(), noun);
      }
    });
  }

  return (
    <section className="pt-card pt-card--danger">
      {dialog}
      <div className="pt-section-head">
        <span className="pt-icon-chip pt-icon-chip--danger">
          <DeleteRegular />
        </span>
        <div>
          <h2>Manage notes</h2>
          <p>Whole-document actions. Each one asks for confirmation first.</p>
        </div>
      </div>

      <div className="pt-danger-actions">
        <Button
          className="pt-btn-danger"
          icon={<DeleteRegular />}
          onClick={() =>
            void confirmRun(
              "Remove ALL genuine footnotes in the document? This cannot be undone selectively.",
              { title: "Remove footnotes", confirmLabel: "Remove footnotes" },
              () => removeFootnotes(),
              "footnote(s) removed"
            )
          }
        >
          Remove Footnotes
        </Button>
        <Button
          className="pt-btn-danger"
          icon={<DeleteRegular />}
          onClick={() =>
            void confirmRun(
              "Remove ALL genuine endnotes in the document? This cannot be undone selectively.",
              { title: "Remove endnotes", confirmLabel: "Remove endnotes" },
              () => removeEndnotes(),
              "endnote(s) removed"
            )
          }
        >
          Remove Endnotes
        </Button>
        <Button
          className="pt-btn-danger"
          icon={<DocumentTextRegular />}
          onClick={() =>
            void confirmRun(
              "Convert ALL endnotes to plain text at the document end?",
              { title: "Convert endnotes", confirmLabel: "Convert to text" },
              () => convertEndnoteToText(),
              "endnote(s) converted to text"
            )
          }
        >
          Endnotes → Text
        </Button>
      </div>
    </section>
  );
}
