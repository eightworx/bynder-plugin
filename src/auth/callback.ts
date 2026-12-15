/* global Office, window */
/* OAuth redirect target: hands the query string (code/state) back to the task pane. */
Office.onReady(() => {
  Office.context.ui.messageParent(JSON.stringify({ search: window.location.search }));
});
