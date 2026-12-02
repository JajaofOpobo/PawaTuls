import React, { useState } from "react";
import {
  Button,
  FluentProvider,
  Toast,
  ToastTitle,
  Toaster,
  useToastController,
  webLightTheme,
} from "@fluentui/react-components";
import { FootnotePanel } from "./FootnotePanel";
import { NumberingSection } from "./NumberingSection";
import { ProfilesSection } from "./ProfilesSection";
import { ErrorBanner } from "./shared/ErrorBanner";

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
    <FluentProvider theme={webLightTheme}>
      <Toaster toasterId={TOASTER_ID} />
      <ErrorBanner message={error} onDismiss={() => setError(null)} />
      {view === "home" && (
        <div>
          <h2>PawaTuls</h2>
          <p>Use the PawaTuls tab on the ribbon, or open a workspace here:</p>
          <Button appearance="primary" onClick={() => navigate("footnotes")}>
            Review Footnotes
          </Button>
          <Button onClick={() => navigate("tools")}>Formatting Tools</Button>
        </div>
      )}
      {view === "footnotes" && (
        <div>
          <Button appearance="subtle" onClick={() => navigate("home")}>
            Back
          </Button>
          <h2>Review Footnotes</h2>
          <FootnotePanel setError={setError} />
        </div>
      )}
      {view === "tools" && (
        <div>
          <Button appearance="subtle" onClick={() => navigate("home")}>
            Back
          </Button>
          <h2>Formatting Tools</h2>
          <NumberingSection setError={setError} notify={notify} />
          <ProfilesSection setError={setError} notify={notify} />
        </div>
      )}
    </FluentProvider>
  );
}
