# Analyse der Teams App Codebase

## **Architektur-Übersicht**

Die Anwendung ist eine **hybride Teams Tab-App** mit:
- **Frontend**: React-basierte Tab-Komponente (Vite + TypeScript)
- **Backend**: Node.js-Server mit Microsoft Teams SDK
- **Echtzeit-Kommunikation**: WebSocket-Integration für Live-Meeting-Zusammenfassungen

---

## **1. Backend-Implementierung**

### Datei: `src/index.ts`

```typescript
const app = new App({
  logger: new ConsoleLogger("tab", { level: "debug" }),
  plugins: plugins,
});

app.tab("home", path.join(__dirname, "./client"));
```

**Funktionsweise:**
- Verwendet `@microsoft/teams.apps` SDK
- Erstellt einen HTTPS-Server mit SSL-Zertifikaten (für lokale Entwicklung)
- Registriert eine Tab-Route `/tabs/home`
- Hostet das kompilierte Frontend aus `./client` (Vite Build-Output)
- Port: **53000** (siehe `m365agents.local.yml`)

**Plugins:**
- `DevtoolsPlugin`: Entwickler-Tools für Debugging
- `HttpPlugin`: HTTPS-Support mit selbstsignierten Zertifikaten

---

## **2. Frontend-Struktur**

### **Entry Point: `src/Tab/client.tsx`**

```typescript
const params = new URLSearchParams(window.location.search);
const view = params.get("view");
const RootComponent = view === "config" ? ConfigureTab : App;
```

**Routing-Logik:**
- **`?view=config`** → Zeigt `ConfigureTab` (Tab-Konfigurationsseite)
- **Kein Parameter** → Zeigt `App` (Haupt-Tab-Komponente)

---

### **Konfigurations-Tab: `src/Tab/ConfigureTab.tsx`**

```typescript
teamsJs.pages.config.registerOnSaveHandler(async (saveEvent) => {
  await teamsJs.pages.config.setConfig({
    entityId: ENTITY_ID,
    contentUrl: runtimeUrl.toString(),
    // ...
  });
  saveEvent.notifySuccess();
});
```

**Zweck:**
- Wird **beim Hinzufügen des Tabs** zu einem Meeting angezeigt
- Konfiguriert die Tab-URL und Einstellungen
- Speichert `entityId: "assistantapp-summary-tab"`

---

### **Haupt-App: `src/Tab/App.tsx`**

Dies ist die Kern-Komponente mit komplexer Funktionalität:

#### **A. Teams-Initialisierung**

```typescript
await teamsJs.app.initialize();
const context = await teamsJs.app.getContext();
```

**Abrufen von:**
- `context.meeting.id` → Meeting-Identifikator
- `context.chat.id` / `context.team.groupId` → Fallback-IDs
- Meeting-Join-URL via `teamsJs.meeting.getMeetingDetailsVerbose()`

#### **B. WebSocket-Verbindung**

```typescript
const endpoint = `${WEBSOCKET_BASE_URL}/${encodeURIComponent(botId)}/`;
const ws = new WebSocket(endpoint);
```

**Konfiguration:**
- Base-URL: `wss://supersweetly-divisi-li.ngrok-free.dev/ws/summary`
- Dynamische Bot-ID aus Teams-Kontext oder Hardcoded-Fallback
- **Ereignis-Handler:**
  - `onopen`: Setzt Status auf "Connected"
  - `onmessage`: Parst JSON-Payloads (`summary`-Feld)
  - `onerror` / `onclose`: Fehlerbehandlung

#### **C. Bot-Erstellung**

```typescript
const handleCreateBot = async () => {
  const response = await fetch("http://localhost:8001/api/stt/create-bot/", {
    method: "POST",
    body: JSON.stringify({
      meeting_url: meetingUrl,
      bot_name: "Summary Bot",
    }),
  });
  const data = await response.json();
  connectToWebSocket(data.bot_id);
};
```

**Flow:**
1. Sendet POST-Request mit Meeting-URL
2. Backend erstellt Bot und gibt `bot_id` zurück
3. WebSocket verbindet sich mit dieser Bot-ID

#### **D. Meeting-Skript-Trigger**

```typescript
const startMeetingSummary = async () => {
  await fetch(MEETING_SCRIPT_ENDPOINT, {
    method: "POST",
    body: JSON.stringify({ botId: activeBotId, meetingUrl }),
  });
};
```

**Endpoint:** `https://supersweetly-divisi-li.ngrok-free.dev/api/start-summary`

**Validierung:**
- Prüft ob `meetingUrl` und `activeBotId` vorhanden
- Zeigt Status-Feedback (`running` / `success` / `error`)

---

## **3. State-Management**

Die App verwendet **React Hooks** für Zustandsverwaltung:

| State | Typ | Zweck |
|-------|-----|-------|
| `content` | `string` | Teams-Kontext-Anzeige |
| `connectionStatus` | `"Connecting"` \| `"Connected"` \| `"Disconnected"` \| `"Error"` | WebSocket-Status |
| `activeBotId` | `string` | Aktuelle Bot-Identifikation |
| `meetingUrl` | `string` | Join-URL des Meetings |
| `latestMessage` | `Message \| null` | Neueste WebSocket-Nachricht |
| `scriptStatus` | `"idle"` \| `"running"` \| `"success"` \| `"error"` | Backend-Skript-Status |

**`wsRef`**: Persistente WebSocket-Referenz via `useRef`

---

## **4. Build-Konfiguration**

### **Frontend: `vite.config.js`**

```javascript
export default defineConfig({
  plugins: [react()],
  base: "/tabs/home",
  esbuild: { tsconfigRaw: fs.readFileSync("./tsconfig.app.json") },
});
```

- **Output:** `dist/client/` (siehe `package.json`)
- **Base-Path:** `/tabs/home` (muss mit Backend-Route übereinstimmen)

### **Backend: `tsup.config.js`**

```javascript
module.exports = {
  format: ["cjs", "esm"],
  entry: ["src/index.ts"],
  outDir: "dist",
};
```

- **Output:** `dist/index.js` (CommonJS + ESM)
- **TypeScript-Kompilierung** mit Source Maps

---

## **5. Deployment-Flow**

### **Lokal: `m365agents.local.yml`**

```yaml
deploy:
  - uses: devTool/install
    with:
      devCert:
        trust: true  # Installiert SSL-Zertifikate
  - uses: cli/runNpmCommand
    with:
      args: install --no-audit
```

**Schritte:**
1. Erstellt App in Teams Developer Portal
2. Generiert SSL-Zertifikate (→ `.localConfigs`)
3. Baut Frontend (`npm run build:frontend`)
4. Startet Backend (`npm run start`)

### **Azure: `m365agents.yml`**

```yaml
deploy:
  - uses: azureAppService/zipDeploy
    with:
      artifactFolder: .
      resourceId: ${{TAB_AZURE_APP_SERVICE_RESOURCE_ID}}
```

**Infrastruktur: `infra/azure.bicep`**
- **App Service Plan:** F1 (Free Tier)
- **Node.js Version:** ~22
- **IIS-Konfiguration:** `web.config` routet zu `dist/index.js`

---

## **6. App-Manifest**

### Datei: `appPackage/manifest.json`

```json
"configurableTabs": [{
  "configurationUrl": "${{TAB_ENDPOINT}}/tabs/home?view=config",
  "scopes": ["team", "groupChat"],
  "context": ["meetingChatTab", "meetingDetailsTab", "meetingSidePanel"]
}],
"staticTabs": [{
  "entityId": "assistant-meeting-tab",
  "contentUrl": "${{TAB_ENDPOINT}}/tabs/home",
  "scopes": ["groupChat"]
}]
```

**Berechtigungen:**
- `OnlineMeeting.ReadBasic.Chat`
- `OnlineMeetingParticipant.Read.Chat`
- `MeetingStage.Write.Chat`

---

## **Zusammenfassung**

Die App implementiert ein **Echtzeit-Meeting-Transkriptions-System**:

1. **Tab wird zu Meeting hinzugefügt** → ConfigureTab speichert Konfiguration
2. **App lädt** → Holt Meeting-Kontext von Teams SDK
3. **Bot wird erstellt** → POST zu `localhost:8001/api/stt/create-bot/`
4. **WebSocket-Verbindung** → Lauscht auf `wss://.../ws/summary/{botId}/`
5. **Backend-Skript startet** → Transkription beginnt
6. **Nachrichten streamen live** → Werden in UI angezeigt

### **Technologie-Stack**

- **Frontend:** React 19 + Vite
- **Backend:** Microsoft Teams SDK v2
- **Kommunikation:** WebSockets (Real-time)
- **Typisierung:** TypeScript
- **Deployment:** Azure App Service

---

## **Dateistruktur**

```
Assistant_App/
├── src/
│   ├── index.ts                 # Backend-Server
│   └── Tab/
│       ├── client.tsx           # Frontend Entry Point
│       ├── App.tsx              # Haupt-Komponente
│       ├── ConfigureTab.tsx     # Konfigurations-UI
│       ├── App.css              # Styles
│       └── vite-env.d.ts        # Type Definitions
├── appPackage/
│   ├── manifest.json            # Teams App Manifest
│   └── build/
│       └── manifest.local.json  # Lokale Manifest-Variante
├── infra/
│   ├── azure.bicep              # Azure Infrastructure
│   └── azure.parameters.json    # Deployment-Parameter
├── m365agents.yml               # Azure Deployment Config
├── m365agents.local.yml         # Lokale Development Config
├── vite.config.js               # Frontend Build Config
├── tsup.config.js               # Backend Build Config
├── package.json                 # Dependencies & Scripts
└── web.config                   # IIS Configuration
```

---

## **Entwicklungs-Workflow**

### Lokales Starten

```bash
# Installation
npm install

# Lokale Entwicklung starten
npm run dev:teamsfx
```

### Build-Befehle

```bash
# Frontend bauen
npm run build:frontend

# Backend bauen
npm run build:backend

# Beide bauen
npm run build
```

### Deployment

```bash
# Azure Deployment
# (via Microsoft 365 Agents Toolkit CLI)
atk deploy --env dev
```
