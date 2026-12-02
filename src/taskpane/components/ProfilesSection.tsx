import React, { useState } from "react";
import {
  Accordion,
  AccordionHeader,
  AccordionItem,
  AccordionPanel,
  Button,
  Dropdown,
  Option,
  Radio,
  RadioGroup,
  Textarea,
} from "@fluentui/react-components";
import { CopyRegular, PaintBrushRegular } from "@fluentui/react-icons";
import {
  BUILTIN_PROFILES,
  applyProfile,
  exportProfile,
  importProfile,
} from "../../formatting/profiles";
import { FormattingProfile } from "../../shared/types";
import { SectionProps } from "./NumberingSection";

export function ProfilesSection({
  setError,
  notify,
}: SectionProps): React.JSX.Element {
  const [profiles, setProfiles] = useState<FormattingProfile[]>(BUILTIN_PROFILES);
  const [selectedProfile, setSelectedProfile] = useState<string>(BUILTIN_PROFILES[0].id);
  const [profileScope, setProfileScope] = useState<"selection" | "document">("selection");
  const [importText, setImportText] = useState("");

  const activeProfile = profiles.find((p) => p.id === selectedProfile) ?? profiles[0];

  let exportJson = "";
  try {
    exportJson = exportProfile(activeProfile);
  } catch {
    exportJson = "";
  }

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

  async function copyExport(): Promise<void> {
    try {
      await navigator.clipboard.writeText(exportJson);
      notify("Profile JSON copied");
    } catch {
      setError("Could not copy the profile JSON to the clipboard.");
    }
  }

  return (
    <section className="pt-card pt-card--profiles">
      <div className="pt-section-head">
        <span className="pt-icon-chip pt-icon-chip--profiles">
          <PaintBrushRegular />
        </span>
        <div>
          <h2>Court Profiles</h2>
          <p>Apply a consistent court-ready format to a selection or the document.</p>
        </div>
      </div>

      <div className="pt-field">
        <span className="pt-field-label">Profile</span>
        <Dropdown
          className="pt-dropdown"
          value={activeProfile.name}
          selectedOptions={[activeProfile.id]}
          onOptionSelect={(_, data) => {
            if (data.optionValue) setSelectedProfile(data.optionValue);
          }}
        >
          {profiles.map((p) => (
            <Option key={p.id} value={p.id}>
              {p.name}
            </Option>
          ))}
        </Dropdown>
        {activeProfile.description !== undefined && (
          <p className="pt-hint">{activeProfile.description}</p>
        )}
      </div>

      <div className="pt-field">
        <span className="pt-field-label">Scope</span>
        <RadioGroup
          className="pt-segmented"
          value={profileScope}
          onChange={(_, data) =>
            setProfileScope(data.value as "selection" | "document")
          }
          layout="horizontal"
        >
          <Radio value="selection" label="Selection" />
          <Radio value="document" label="Document" />
        </RadioGroup>
      </div>

      <Button
        appearance="primary"
        icon={<PaintBrushRegular />}
        onClick={() =>
          void runCount(
            applyProfile(activeProfile, profileScope),
            "paragraph(s) formatted"
          )
        }
      >
        Apply Profile
      </Button>

      <Accordion className="pt-accordion" collapsible>
        <AccordionItem value="transfer">
          <AccordionHeader>Import or export a profile</AccordionHeader>
          <AccordionPanel>
            <div className="pt-field">
              <label className="pt-field-label" htmlFor="profile-import">
                Paste profile JSON
              </label>
              <Textarea
                id="profile-import"
                placeholder="Paste a PawaTuls profile JSON object"
                value={importText}
                onChange={(_, data) => setImportText(data.value)}
              />
            </div>
            <Button
              appearance="secondary"
              onClick={() => {
                const result = importProfile(importText);
                if (result.error || !result.data) {
                  setError(result.error ?? "Import failed.");
                  return;
                }
                setProfiles((prev) => {
                  const without = prev.filter((p) => p.id !== result.data!.id);
                  return [...without, result.data!];
                });
                setSelectedProfile(result.data.id);
                setImportText("");
                notify(`Profile "${result.data.name}" imported`);
              }}
            >
              Import Profile
            </Button>

            <div className="pt-divider" />

            <div className="pt-field">
              <span className="pt-field-label">Current profile JSON</span>
              <Textarea aria-label="Export profile JSON" readOnly value={exportJson} />
            </div>
            <Button
              appearance="secondary"
              icon={<CopyRegular />}
              onClick={() => void copyExport()}
            >
              Copy JSON
            </Button>
          </AccordionPanel>
        </AccordionItem>
      </Accordion>
    </section>
  );
}
