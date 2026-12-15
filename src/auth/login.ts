/* global window, document, URL, URLSearchParams */
/* Dialog start page: forwards to the Bynder authorize URL (dialogs must begin on the add-in origin). */

import { cleanDomain, loadAppConfig } from "../services/config";

(async () => {
  const to = new URLSearchParams(window.location.search).get("to");
  const { bynderDomain } = await loadAppConfig();
  let target: URL | null = null;
  try {
    target = to ? new URL(to) : null;
  } catch {
    target = null;
  }
  // Only forward to the configured Bynder portal, so this page cannot be used as an open redirect.
  if (
    target &&
    target.protocol === "https:" &&
    bynderDomain &&
    target.host === cleanDomain(bynderDomain)
  ) {
    window.location.replace(target.toString());
  } else {
    document.body.textContent = "Invalid sign-in request.";
  }
})();
