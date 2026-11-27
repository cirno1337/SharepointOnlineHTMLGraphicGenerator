import { BridgeSession, realDeps } from './bridgeSession';

/**
 * Service worker. It only reacts to messages from this extension's own popup; it has no content scripts, no
 * externally_connectable surface and it does not listen to any browser event. State is in memory only.
 */
const session = new BridgeSession(realDeps());
const POPUP_URL = chrome.runtime.getURL('popup.html');

chrome.runtime.onMessage.addListener((message, sender, sendResponse) => {
  if (sender.id !== chrome.runtime.id || sender.url !== POPUP_URL) return false;
  const m = message as { type?: string; code?: unknown; tabId?: unknown } | null;
  if (m?.type === 'status') {
    sendResponse(session.getStatus());
    return false;
  }
  if (m?.type === 'connect' && typeof m.code === 'string' && typeof m.tabId === 'number') {
    void session.connect(m.code, m.tabId).then(sendResponse);
    return true;
  }
  if (m?.type === 'disconnect') {
    void session.disconnect().then(() => sendResponse(session.getStatus()));
    return true;
  }
  return false;
});
