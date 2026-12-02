import React, { useState } from "react";
import {
  Badge,
  Button,
  FluentProvider,
  Toast,
  ToastTitle,
  Toaster,
  useToastController,
} from "@fluentui/react-components";
import {
  ArrowLeftRegular,
  ArrowRightRegular,
  BookRegular,
  ChevronRightRegular,
  InfoRegular,
  ShieldRegular,
  SparkleRegular,
  WrenchRegular,
} from "@fluentui/react-icons";
import { FootnotePanel } from "./FootnotePanel";
import { NumberingSection } from "./NumberingSection";
import { ProfilesSection } from "./ProfilesSection";
import { ErrorBanner } from "./shared/ErrorBanner";
import { pawaLightTheme } from "../theme";

/* global window */

type View = "home" | "footnotes" | "tools";

const TOASTER_ID = "pawa-tools-toaster";

function readView(): View {
  const tab = new URLSearchParams(window.location.search).get("tab");
  if (tab === "footnotes") {
    return "footnotes";
  }
  if (tab === "tools") {
    return "tools";
  }
  return "home";
}

/**
 * The task pane is the only add-in surface (besides quick ribbon commands)
 * allowed to call Word.run. Office dialogs may only use messageParent and
 * isSetSupported, so document work belongs here.
 */
export function App(): React.JSX.Element {
  const [view, setView] = useState<View>(readView);
  const [error, setError] = useState<string | null>(null);
  const { dispatchToast } = useToastController(TOASTER_ID);

  function notify(title: string): void {
    dispatchToast(
      <Toast>
        <ToastTitle>{title}</ToastTitle>
      </Toast>,
      { intent: "success" }
    );
  }

  function navigate(next: View): void {
    setError(null);
    setView(next);
    const url = next === "home" ? "taskpane.html" : `taskpane.html?tab=${next}`;
    window.history.replaceState({}, "", url);
  }

  return (
    <FluentProvider theme={pawaLightTheme} className="pt-root">
      <Toaster toasterId={TOASTER_ID} position="top-end" />
      <div className="pt-app">
        <header className="pt-appbar">
          <div className="pt-brand">
            <img
              className="pt-brand-mark"
              src="assets/icon-80.png"
              alt=""
              aria-hidden="true"
            />
            <div className="pt-brand-copy">
              <span className="pt-brand-name">PawaTuls</span>
              <span className="pt-brand-sub">Word formatting &amp; citations</span>
            </div>
          </div>
          <Badge appearance="tint" color="success" size="small">
            Word ready
          </Badge>
        </header>

        <main className="pt-main">
          <ErrorBanner message={error} onDismiss={() => setError(null)} />
          {view === "home" && <Home navigate={navigate} />}
          {view === "footnotes" && (
            <div className="pt-workspace">
              <WorkspaceHeader
                title="Review Footnotes"
                description="Scan pasted citations, verify each match, then convert approved notes into genuine Word footnotes."
                icon={<BookRegular />}
                tone="footnotes"
                onBack={() => navigate("home")}
              />
              <FootnotePanel setError={setError} notify={notify} />
            </div>
          )}
          {view === "tools" && (
            <div className="pt-workspace">
              <WorkspaceHeader
                title="Formatting Tools"
                description="Audit numbering and apply court-ready profiles without leaving the document."
                icon={<WrenchRegular />}
                tone="tools"
                onBack={() => navigate("home")}
              />
              <NumberingSection setError={setError} notify={notify} />
              <ProfilesSection setError={setError} notify={notify} />
            </div>
          )}
        </main>

        <footer className="pt-footer">
          <span>PawaTuls</span>
          <span aria-hidden="true">·</span>
          <span>Chambers</span>
        </footer>
      </div>
    </FluentProvider>
  );
}

function Home({ navigate }: { navigate: (view: View) => void }): React.JSX.Element {
  return (
    <div className="pt-home">
      <section className="pt-hero">
        <div className="pt-hero-kicker">
          <SparkleRegular />
          PawaTuls for Word
        </div>
        <h1>Clean documents. Confident citations.</h1>
        <p>
          Convert pasted footnotes, apply court-ready formatting, and clean up
          structure without leaving Word.
        </p>
        <div className="pt-hero-actions">
          <Button
            className="pt-hero-primary"
            appearance="primary"
            icon={<BookRegular />}
            onClick={() => navigate("footnotes")}
          >
            Review Footnotes
          </Button>
          <Button
            className="pt-hero-secondary"
            appearance="secondary"
            icon={<WrenchRegular />}
            onClick={() => navigate("tools")}
          >
            Formatting Tools
          </Button>
        </div>
        <div className="pt-hero-note">
          <ShieldRegular />
          Read/write access stays inside this document.
        </div>
      </section>

      <div className="pt-workspace-grid">
        <button
          type="button"
          className="pt-workspace-card pt-workspace-card--footnotes"
          onClick={() => navigate("footnotes")}
        >
          <span className="pt-workspace-icon">
            <BookRegular />
          </span>
          <span className="pt-workspace-copy">
            <span className="pt-workspace-title">Review Footnotes</span>
            <span className="pt-workspace-desc">
              Scan pasted citations, verify matches, and convert them to genuine
              Word footnotes.
            </span>
          </span>
          <ChevronRightRegular className="pt-workspace-chevron" />
        </button>

        <button
          type="button"
          className="pt-workspace-card pt-workspace-card--tools"
          onClick={() => navigate("tools")}
        >
          <span className="pt-workspace-icon">
            <WrenchRegular />
          </span>
          <span className="pt-workspace-copy">
            <span className="pt-workspace-title">Formatting Tools</span>
            <span className="pt-workspace-desc">
              Audit numbering, repair issues, and apply Court Body or Court
              Heading profiles.
            </span>
          </span>
          <ChevronRightRegular className="pt-workspace-chevron" />
        </button>
      </div>

      <section className="pt-tip">
        <InfoRegular />
        <p>
          <strong>Ribbon tip:</strong> Review Footnotes and All Tools stay one
          click away. Cleanup, tables, references, and selection helpers live in
          labelled menus.
        </p>
      </section>
    </div>
  );
}

function WorkspaceHeader({
  title,
  description,
  icon,
  tone,
  onBack,
}: {
  title: string;
  description: string;
  icon: React.JSX.Element;
  tone: "footnotes" | "tools";
  onBack: () => void;
}): React.JSX.Element {
  return (
    <header className="pt-workspace-head">
      <Button
        appearance="subtle"
        size="small"
        icon={<ArrowLeftRegular />}
        onClick={onBack}
      >
        All workspaces
      </Button>
      <div className="pt-workspace-title-row">
        <span className={`pt-workspace-emblem pt-workspace-emblem--${tone}`}>
          {icon}
        </span>
        <div>
          <h1>{title}</h1>
          <p>{description}</p>
        </div>
      </div>
      <div className="pt-workspace-shortcut">
        <ArrowRightRegular />
        Open from the PawaTuls ribbon at any time
      </div>
    </header>
  );
}
