/* Dialog start page: forwards to the Bynder authorize URL (dialogs must begin on the add-in origin). */
const to = new URLSearchParams(window.location.search).get("to");
if (to && new URL(to).protocol === "https:") {
  window.location.replace(to);
}
