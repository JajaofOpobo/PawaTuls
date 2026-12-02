import React from "react";
import {
  Button,
  MessageBar,
  MessageBarActions,
  MessageBarBody,
  MessageBarTitle,
} from "@fluentui/react-components";
import { DismissRegular } from "@fluentui/react-icons";

export interface ErrorBannerProps {
  message: string | null;
  onDismiss: () => void;
}

export function ErrorBanner({
  message,
  onDismiss,
}: ErrorBannerProps): React.JSX.Element | null {
  if (message === null) {
    return null;
  }
  return (
    <MessageBar className="pt-error" intent="error" layout="multiline">
      <MessageBarBody>
        <MessageBarTitle>Something went wrong</MessageBarTitle>
        {message}
      </MessageBarBody>
      <MessageBarActions>
        <Button
          aria-label="Dismiss error"
          appearance="transparent"
          icon={<DismissRegular />}
          onClick={onDismiss}
        />
      </MessageBarActions>
    </MessageBar>
  );
}
