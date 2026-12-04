import { useEffect, useState } from "react";
import { createRoot } from "react-dom/client";
import type { AppDocumentState } from "../mirador/api.ts";
import type { GoogleSheet } from "../shared/document.ts";
import { App } from "./App.tsx";
import styles from "./styles.css" with { type: "text" };

function Root() {
  const [state, setState] = useState<AppDocumentState<GoogleSheet> | null>(null);
  useEffect(() => window.mirador.onState((next) => setState(next as AppDocumentState<GoogleSheet>)), []);
  return state && <App state={state} />;
}

document.head.append(Object.assign(document.createElement("style"), { textContent: styles }));
const root = document.body.appendChild(document.createElement("div"));
createRoot(root).render(<Root />);
