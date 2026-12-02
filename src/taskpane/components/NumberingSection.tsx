import React, { useState } from "react";
import {
  Badge,
  Button,
  Radio,
  RadioGroup,
} from "@fluentui/react-components";
import {
  ArrowSyncRegular,
  CheckmarkCircleRegular,
  SearchRegular,
  TextBulletListSquareRegular,
  WarningRegular,
} from "@fluentui/react-icons";
import {
  applyRepairPlan,
  auditNumbering,
  previewRepair,
} from "../../formatting/numbering";
import {
  NumberedParagraph,
  NumberingIssue,
  NumberingRepairPlan,
} from "../../shared/types";

export interface SectionProps {
  setError: (e: string | null) => void;
  notify: (title: string) => void;
}

function issueLabel(issue: string): string {
  const words = issue.replace(/-/g, " ");
  return words.charAt(0).toUpperCase() + words.slice(1);
}

export function NumberingSection({
  setError,
  notify,
}: SectionProps): React.JSX.Element {
  const [numberScope, setNumberScope] = useState<"selection" | "document">("selection");
  const [numberItems, setNumberItems] = useState<NumberedParagraph[]>([]);
  const [numberIssues, setNumberIssues] = useState<NumberingIssue[]>([]);
  const [repairPlan, setRepairPlan] = useState<NumberingRepairPlan | null>(null);
  const [audited, setAudited] = useState(false);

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

  async function handleAudit(): Promise<void> {
    const result = await auditNumbering(numberScope);
    if (result.error || !result.data) {
      setError(result.error ?? "Audit failed.");
      return;
    }
    setNumberItems(result.data.items);
    setNumberIssues(result.data.issues);
    setRepairPlan(null);
    setAudited(true);
  }

  const nativeCount = numberItems.filter((i) => i.kind === "native").length;
  const manualCount = numberItems.filter((i) => i.kind === "manual").length;

  return (
    <section className="pt-card pt-card--tools">
      <div className="pt-section-head">
        <span className="pt-icon-chip pt-icon-chip--tools">
          <TextBulletListSquareRegular />
        </span>
        <div>
          <h2>Numbering</h2>
          <p>Audit native and manual numbering, then repair what Word cannot.</p>
        </div>
      </div>

      <div className="pt-field">
        <span className="pt-field-label">Scope</span>
        <RadioGroup
          className="pt-segmented"
          value={numberScope}
          onChange={(_, data) =>
            setNumberScope(data.value as "selection" | "document")
          }
          layout="horizontal"
        >
          <Radio value="selection" label="Selection" />
          <Radio value="document" label="Document" />
        </RadioGroup>
      </div>

      <Button
        appearance="primary"
        icon={<SearchRegular />}
        onClick={() => void handleAudit()}
      >
        Audit Numbering
      </Button>

      {audited && (
        <div className="pt-results">
          <div className="pt-stat-grid">
            <div className="pt-stat pt-stat--brand">
              <span className="pt-stat-value">{nativeCount}</span>
              <span className="pt-stat-label">Native list items</span>
            </div>
            <div className="pt-stat pt-stat--warning">
              <span className="pt-stat-value">{manualCount}</span>
              <span className="pt-stat-label">Manual numbers</span>
            </div>
          </div>

          {numberIssues.length === 0 ? (
            <div className="pt-empty pt-empty--success">
              <CheckmarkCircleRegular />
              <p>No numbering issues found.</p>
            </div>
          ) : (
            <ul className="pt-issue-list">
              {numberIssues.map((issue, i) => (
                <li key={i}>
                  <Badge
                    appearance="filled"
                    color={
                      issue.issue === "mixed-style" || issue.issue === "orphan-level"
                        ? "warning"
                        : "danger"
                    }
                    icon={<WarningRegular />}
                  >
                    {issueLabel(issue.issue)}
                  </Badge>
                  <span>
                    Paragraph {issue.paragraphIndex}: {issue.detail}
                  </span>
                </li>
              ))}
            </ul>
          )}

          <div className="pt-actions">
            <Button
              appearance="secondary"
              icon={<ArrowSyncRegular />}
              onClick={() => {
                setRepairPlan(previewRepair(numberIssues, numberItems));
              }}
            >
              Preview Repair
            </Button>
          </div>

          {repairPlan !== null && (
            <div className="pt-subcard">
              {repairPlan.edits.length === 0 ? (
                <p className="pt-note">
                  Nothing to repair. Restarts and mixed styles need manual approval.
                </p>
              ) : (
                <>
                  <h3>Repair preview</h3>
                  <ul className="pt-repair-list">
                    {repairPlan.edits.map((e, i) => (
                      <li key={i}>
                        <span className="pt-repair-index">{e.paragraphIndex}</span>
                        <span className="pt-repair-before">{e.before}</span>
                        <span aria-hidden="true">→</span>
                        <span className="pt-repair-after">{e.after}</span>
                      </li>
                    ))}
                  </ul>
                  <Button
                    appearance="primary"
                    onClick={() =>
                      void runCount(
                        applyRepairPlan(repairPlan, numberScope),
                        "number(s) repaired"
                      )
                    }
                  >
                    Apply Repair
                  </Button>
                </>
              )}
            </div>
          )}

          <p className="pt-note">
            Native lists are managed by Word — repair never edits them.
          </p>
        </div>
      )}
    </section>
  );
}
