import React, { useRef, useState } from "react";
import {
  Button,
  Dialog,
  DialogActions,
  DialogBody,
  DialogContent,
  DialogSurface,
  DialogTitle,
} from "@fluentui/react-components";
import { WarningRegular } from "@fluentui/react-icons";

export interface ConfirmOptions {
  title?: string;
  confirmLabel?: string;
  tone?: "default" | "danger";
}

/**
 * Shared destructive-action confirm (plan R2). Usage:
 *   const { confirm, dialog } = useConfirm();
 *   <Button onClick={() => void confirm("Remove all tables?", {
 *     title: "Remove tables",
 *     confirmLabel: "Remove",
 *     tone: "danger",
 *   }).then(ok => { if (ok) void run(...); })} />
 *   {dialog}
 */
export function useConfirm(): {
  confirm: (message: string, options?: ConfirmOptions) => Promise<boolean>;
  dialog: React.JSX.Element;
} {
  const [open, setOpen] = useState(false);
  const [message, setMessage] = useState("");
  const [options, setOptions] = useState<ConfirmOptions>({});
  const resolveRef = useRef<(ok: boolean) => void>(() => {});

  function confirm(next: string, nextOptions?: ConfirmOptions): Promise<boolean> {
    setMessage(next);
    setOptions(nextOptions ?? {});
    setOpen(true);
    return new Promise<boolean>((resolve) => {
      resolveRef.current = resolve;
    });
  }

  function close(ok: boolean): void {
    setOpen(false);
    resolveRef.current(ok);
  }

  const tone = options.tone ?? "default";
  const dialog = (
    <Dialog
      open={open}
      onOpenChange={(_, data) => {
        if (!data.open) {
          close(false);
        }
      }}
    >
      <DialogSurface className={`pt-confirm pt-confirm--${tone}`}>
        <DialogBody>
          <DialogTitle className="pt-confirm-title">
            {tone === "danger" && (
              <span className="pt-confirm-icon" aria-hidden="true">
                <WarningRegular />
              </span>
            )}
            {options.title ?? "Confirm change"}
          </DialogTitle>
          <DialogContent className="pt-confirm-content">{message}</DialogContent>
          {tone === "danger" && (
            <div className="pt-confirm-note">
              Review the document selection before continuing. This action may change its content.
            </div>
          )}
          <DialogActions>
            <Button appearance="secondary" onClick={() => close(false)}>
              Cancel
            </Button>
            <Button
              appearance="primary"
              className={tone === "danger" ? "pt-btn-danger-solid" : undefined}
              onClick={() => close(true)}
            >
              {options.confirmLabel ?? "Apply"}
            </Button>
          </DialogActions>
        </DialogBody>
      </DialogSurface>
    </Dialog>
  );

  return { confirm, dialog };
}
