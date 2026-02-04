import { StrictMode } from "react";
import { createRoot } from "react-dom/client";

import App from "./App";
import ConfigureTab from "./ConfigureTab";

const params = new URLSearchParams(window.location.search);
const view = params.get("view");
const RootComponent = view === "config" ? ConfigureTab : App;

createRoot(document.getElementById("root")!).render(
  <StrictMode>
    <RootComponent />
  </StrictMode>
);
