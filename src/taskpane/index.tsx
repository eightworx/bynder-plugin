import * as React from "react";
import { createRoot } from "react-dom/client";
import App from "./components/App";
import { AppConfig, loadAppConfig } from "../services/config";
import { initLanguage } from "../services/i18n";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";

/* global document, Office, module, require, HTMLElement */

const title = "Bynder Assets";

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

let appConfig: AppConfig | undefined;

function render(Component: typeof App) {
  if (!appConfig) return;
  root?.render(
    <FluentProvider theme={webLightTheme}>
      <Component title={title} appConfig={appConfig} />
    </FluentProvider>
  );
}

/* Render application after Office initializes */
Office.onReady(async () => {
  appConfig = await loadAppConfig();
  document.documentElement.lang = initLanguage(appConfig.language, Office.context.displayLanguage);
  render(App);
});

if ((module as any).hot) {
  (module as any).hot.accept("./components/App", () => {
    render(require("./components/App").default);
  });
}
