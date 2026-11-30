// Test-only CDP transport. The runner executes the real DOM driver in a separate browser target.
(() => {
  const port = new EventTarget();
  port.postMessage = request => window.RNowChatTestRequest(JSON.stringify(request));
  window.RNowChatTestReply = response => port.dispatchEvent(new MessageEvent("message",{data:response}));
  window.chrome.webview = port;
})();
