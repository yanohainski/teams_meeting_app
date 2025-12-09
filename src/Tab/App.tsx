import React from "react";
import * as teamsJs from "@microsoft/teams-js";

import "./App.css";

const WEBSOCKET_BASE_URL = "wss://supersweetly-divisi-li.ngrok-free.dev/ws/summary";
// Set this to a specific bot/chat identifier to bypass Teams context lookups.
const HARDCODED_BOT_ID = "bot_N8dIxaRucvfKkeP2"; // e.g. "test-bot-id"
// Optional HTTPS endpoint the tab can call to trigger backend automation for a meeting.
const MEETING_SCRIPT_ENDPOINT = "https://supersweetly-divisi-li.ngrok-free.dev/api/start-summary";


type Message = {
  id: string;
  body: string;
  time: string;
};

export default function App() {
  const [content, setContent] = React.useState("Connecting to Microsoft Teams…");
  const [connectionStatus, setConnectionStatus] = React.useState("Disconnected");
  const [activeBotId, setActiveBotId] = React.useState<string>("");
  const [meetingUrl, setMeetingUrl] = React.useState<string>("");
  const [scriptStatus, setScriptStatus] = React.useState<"idle" | "running" | "success" | "error">("idle");
  const [scriptMessage, setScriptMessage] = React.useState<string>("");
  const [messages, setMessages] = React.useState<Message[]>([]);
  const wsRef = React.useRef<WebSocket | null>(null);

  const loadMeetingJoinUrl = React.useCallback(async () => {
    if (!teamsJs.meeting || typeof teamsJs.meeting.getMeetingDetailsVerbose !== "function") {
      return;
    }

    try {
      const details = await teamsJs.meeting.getMeetingDetailsVerbose();
      const joinLink =
        (details.details as { joinUrl?: string })?.joinUrl ||
        (details.details as { meetingJoinUrl?: string })?.meetingJoinUrl ||
        "";

      if (joinLink) {
        setMeetingUrl(joinLink);
      }
    } catch (error) {
      console.warn("Unable to load meeting details for join URL", error);
    }
  }, []);

  const appendMessage = React.useCallback((body: string) => {
    setMessages((prev) => [
      ...prev,
      {
        id: `${Date.now()}-${prev.length}`,
        body,
        time: new Date().toLocaleTimeString(),
      },
    ]);
  }, []);

  const connectToWebSocket = React.useCallback(
    (botId: string) => {
      if (!botId) {
        console.warn("No bot identifier available for the WebSocket connection.");
        return;
      }

      setActiveBotId(botId);

      if (wsRef.current) {
        wsRef.current.close();
      }

      try {
        setConnectionStatus("Connecting");
        const endpoint = `${WEBSOCKET_BASE_URL}/${encodeURIComponent(botId)}/`;
        const ws = new WebSocket(endpoint);
        wsRef.current = ws;

        ws.onopen = () => {
          setConnectionStatus("Connected");
          appendMessage("Connected to the live stream – waiting for new text…");
        };

        ws.onmessage = (event) => {
          try {
            const payload = JSON.parse(event.data);
            if (payload?.summary) {
              appendMessage(payload.summary);
            } else if (typeof payload === "string") {
              appendMessage(payload);
            } else {
              appendMessage(JSON.stringify(payload, null, 2));
            }
          } catch (error) {
            appendMessage(event.data);
          }
        };

        ws.onerror = (error) => {
          console.error("WebSocket error:", error);
          setConnectionStatus("Error");
          appendMessage("An error occurred while listening to the WebSocket feed.");
        };

        ws.onclose = () => {
          setConnectionStatus("Disconnected");
          appendMessage("WebSocket connection closed.");
        };
      } catch (error) {
        console.error("Error connecting to WebSocket:", error);
        setConnectionStatus("Error");
        appendMessage("Unable to connect to the WebSocket endpoint.");
      }
    },
    [appendMessage]
  );

  React.useEffect(() => {
    let canceled = false;

    const init = async () => {
      try {
        await teamsJs.app.initialize();
        const context = await teamsJs.app.getContext();
        if (canceled) {
          return;
        }

        const hostName = context?.app?.host?.name ?? "Microsoft 365";
        setContent(`Hello from your ${hostName} tab 👋`);

        if (context?.meeting?.id) {
          loadMeetingJoinUrl();
        } else {
          setMeetingUrl("");
        }

        const botId =
          HARDCODED_BOT_ID ||
          context?.meeting?.id ||
          context?.chat?.id ||
          context?.team?.groupId ||
          context?.user?.id ||
          "local_dev_bot";

        connectToWebSocket(botId);
      } catch (error) {
        if (canceled) {
          return;
        }
        console.warn("Unable to retrieve Teams context, falling back to local mode.", error);
        setContent("Running outside Microsoft Teams – still listening for WebSocket updates.");
        connectToWebSocket(HARDCODED_BOT_ID || "local_dev_bot");
      }
    };

    init();

    return () => {
      canceled = true;
      if (wsRef.current) {
        wsRef.current.close();
      }
    };
  }, [connectToWebSocket, loadMeetingJoinUrl]);

  const statusClass = `status-pill status-${connectionStatus.toLowerCase()}`;

  const startMeetingSummary = async () => {
    if (!MEETING_SCRIPT_ENDPOINT) {
      return;
    }

    if (!meetingUrl) {
      setScriptStatus("error");
      setScriptMessage("Meeting URL not available yet.");
      return;
    }

    if (!activeBotId) {
      setScriptStatus("error");
      setScriptMessage("Bot id missing – connect to Teams or set HARDCODED_BOT_ID.");
      return;
    }

    try {
      setScriptStatus("running");
      setScriptMessage("Notifying backend to start the summarization script…");

      const response = await fetch(MEETING_SCRIPT_ENDPOINT, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
        },
        body: JSON.stringify({
          botId: activeBotId,
          meetingUrl,
        }),
      });

      if (!response.ok) {
        throw new Error(`Backend returned ${response.status}`);
      }

      setScriptStatus("success");
      setScriptMessage("Script started. Watch for summaries below.");
    } catch (error) {
      console.error("Unable to start meeting summary script", error);
      setScriptStatus("error");
      setScriptMessage("Unable to reach backend. Check the endpoint and try again.");
    }
  };

  return (
    <div className="App">
      <h1>Live WebSocket Tab</h1>

      {content && (
        <div className="result" aria-live="polite">
          <pre>
            <code>{content}</code>
          </pre>
        </div>
      )}

      <div className="websocket-status">
        <span className={statusClass}>{connectionStatus}</span>
        <div>
          <p>Listening for text pushed by your bot service.</p>
          {activeBotId && (
            <p className="websocket-meta">
              Bot id:&nbsp;<code>{activeBotId}</code>
            </p>
          )}
        </div>
      </div>

      <section className="meeting-controls">
        <header>
          <h2>Meeting context</h2>
          <p>Open this tab inside a meeting to pass its join link to your backend.</p>
        </header>
        <div className="meeting-details">
          <p>
            Meeting URL:&nbsp;
            {meetingUrl ? <code className="truncate">{meetingUrl}</code> : <span>Unavailable</span>}
          </p>
          <button
            type="button"
            onClick={startMeetingSummary}
            disabled={!meetingUrl || scriptStatus === "running"}
          >
            {scriptStatus === "running" ? "Starting…" : "Start summary script"}
          </button>
        </div>
        {scriptMessage && (
          <p className={`script-status script-${scriptStatus}`}>{scriptMessage}</p>
        )}
      </section>

      <section className="messages" aria-live="polite">
        <header>
          <h2>Incoming Text</h2>
          <p>New WebSocket payloads appear here in real time.</p>
        </header>

        {messages.length === 0 ? (
          <div className="empty-state">
            <p>No messages yet. Send text through the WebSocket to see it here.</p>
          </div>
        ) : (
          <ol>
            {messages.map((message) => (
              <li key={message.id} className="message-entry">
                <div className="message-entry__meta">
                  <span>{message.time}</span>
                </div>
                <pre>
                  <code>{message.body}</code>
                </pre>
              </li>
            ))}
          </ol>
        )}
      </section>

      <p>
        Built with the&nbsp;
        <a href="https://aka.ms/teams-ai-library-v2" rel="noopener noreferrer" target="_blank">
          Microsoft Teams SDK
        </a>
        .
      </p>
    </div>
  );
}
