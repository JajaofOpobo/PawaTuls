import React from "react";
import { createRoot } from "react-dom/client";
import { Button, FluentProvider, webLightTheme } from "@fluentui/react-components";
import { InfoRegular, WarningRegular } from "@fluentui/react-icons";
import "./confirm-dialog.css";

/* global document, Office, window */

function ConfirmDialog(): React.JSX.Element {
  let message = "Apply this action to the document?";
  let resultMode = false;
  let resultError = false;
  let feature = "";
  try {
    const params = new URLSearchParams(window.location.search);
    message = params.get("message") ?? message;
    resultMode = params.get("mode") === "result";
    resultError = params.get("error") === "true";
    feature = params.get("title") ?? "";
  } catch {
    // keep default
  }
  const title = feature || (resultMode ? (resultError ? "Could not finish" : "Finished") : "Confirm change");
  const destructive = resultError || (!resultMode && /\b(delete|remove|clear|convert all|merge|collapse)\b/i.test(message));
  const confirmLabel = /\b(delete|remove)\b/i.test(message)
    ? "Remove"
    : /\bconvert\b/i.test(message)
      ? "Convert"
      : /\b(clamp|collapse)\b/i.test(message)
        ? "Clean up"
        : "Apply change";
  function send(value: string): void {
    try {
      Office.context.ui.messageParent(value);
    } catch {
      // parent already gone; nothing to do
    }
  }
  return (
    <FluentProvider theme={webLightTheme}>
      <main className="confirm-shell">
        <section className={`confirm-card${resultMode ? " confirm-card--result" : ""}`} aria-labelledby="confirm-title">
          <div className="confirm-heading">
            <span className={`confirm-icon${destructive ? " confirm-icon--danger" : ""}`} aria-hidden="true">
              {destructive ? <WarningRegular /> : <InfoRegular />}
            </span>
            <div>
              <div className="confirm-kicker">{resultMode ? (resultError ? "Action failed" : "Action complete") : "Document action"}</div>
              <h1 id="confirm-title">{title}</h1>
            </div>
          </div>
          <p className="confirm-message">{message}</p>
          {!resultMode && (
            <p className={`confirm-note${destructive ? " confirm-note--danger" : ""}`}>
              {destructive
                ? "This may remove or alter document content. Review before continuing."
                : "Review the document selection. You can cancel without changing the document."}
            </p>
          )}
          <div className="confirm-actions">
            {!resultMode && <Button appearance="secondary" onClick={() => send("cancel")}>Cancel</Button>}
            <Button
              className={destructive ? "confirm-apply confirm-apply--danger" : "confirm-apply"}
              appearance="primary"
              onClick={() => send(resultMode ? "close" : "confirm")}
            >
              {resultMode ? "Close" : confirmLabel}
            </Button>
          </div>
        </section>
      </main>
    </FluentProvider>
  );
}

const container = document.getElementById("container");
if (container) {
  const root = createRoot(container);
  Office.onReady(() => {
    root.render(<ConfirmDialog />);
  });
}
