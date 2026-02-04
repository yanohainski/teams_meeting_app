import React from "react";
import * as teamsJs from "@microsoft/teams-js";

const ENTITY_ID = "assistantapp-summary-tab";

export default function ConfigureTab() {
  const [status, setStatus] = React.useState("Connecting to Microsoft Teams…");
  const [error, setError] = React.useState<string>("");

  React.useEffect(() => {
    let canceled = false;

    const init = async () => {
      try {
        await teamsJs.app.initialize();
        if (canceled) {
          return;
        }

        teamsJs.pages.config.registerOnSaveHandler(async (saveEvent) => {
          try {
            const runtimeUrl = new URL(window.location.href);
            runtimeUrl.search = "";

            await teamsJs.pages.config.setConfig({
              entityId: ENTITY_ID,
              contentUrl: runtimeUrl.toString(),
              websiteUrl: runtimeUrl.toString(),
              suggestedDisplayName: "Meeting Summary",
            });

            saveEvent.notifySuccess();
          } catch (configError) {
            console.error("Failed to save tab configuration", configError);
            saveEvent.notifyFailure("Unable to configure the meeting tab.");
          }
        });

        await teamsJs.pages.config.setValidityState(true);
        setStatus("Ready to add this tab to your meeting.");
      } catch (err) {
        console.error("Unable to initialize Teams configuration page", err);
        setError("Unable to initialize Microsoft Teams. Please close and reopen the tab.");
      }
    };

    init();

    return () => {
      canceled = true;
    };
  }, []);

  return (
    <div className="App">
      <h1>Meeting summary tab</h1>
      <div className="result" aria-live="polite">
        <pre>
          <code>{error || status}</code>
        </pre>
      </div>
      <p>
        Select <strong>Save</strong> to pin this tab to the meeting. Once saved, the tab listens to your
        WebSocket backend and streams summaries for everyone in the meeting.
      </p>
    </div>
  );
}
