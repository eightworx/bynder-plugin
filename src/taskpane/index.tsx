import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./components/App";
import { loadAppConfig } from "../services/config";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";

/* global document, Office, module, require, HTMLElement */

const title = "Bynder Assets";

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

/* Render application after Office initializes */
Office.onReady(async () => {
  const appConfig = await loadAppConfig();
  root?.render(
    <FluentProvider theme={webLightTheme}>
      <App title={title} appConfig={appConfig} />
    </FluentProvider>
  );
});

if ((module as any).hot) {
  (module as any).hot.accept("./components/App", () => {
    const NextApp = require("./components/App").default;
    root?.render(NextApp);
  });
}
