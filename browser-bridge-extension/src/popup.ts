import { parseBridgeCode } from '../../src/core/bridge/protocol';
import { maskHost } from '../../src/core/sharepoint/url';
import { checkTab, type SessionStatus } from './bridgeSession';

const runtime = chrome.runtime;

const $ = (id: string): HTMLElement => document.getElementById(id) as HTMLElement;
const tabHost = $('tab-host');
const detected = $('detected');
const requested = $('requested');
const message = $('message');
const code = $('code') as HTMLInputElement;
const connect = $('connect') as HTMLButtonElement;
const disconnect = $('disconnect') as HTMLButtonElement;
let tabId: number | null = null;
let tabUrl: string | undefined;

function say(text: string, kind: 'ok' | 'error' | '' = ''): void {
  message.textContent = text; // text only: nothing from a page or a response is ever inserted as HTML
  message.className = kind;
}

function refresh(): void {
  const parsed = parseBridgeCode(code.value);
  if (!parsed) {
    requested.textContent = 'List schema + sample preview (sample rows only after you confirm in Studio)';
    connect.disabled = true;
    if (code.value.trim() !== '') say('The pairing code is not valid.', 'error');
    else say('');
    return;
  }
  const t = checkTab(tabUrl, parsed.host);
  requested.textContent = `List schema + sample preview on ${maskHost(parsed.host)}`;
  if (!t.ok) {
    say(t.message, 'error');
    connect.disabled = true;
    return;
  }
  say('');
  connect.disabled = tabId === null;
}

function showStatus(s: SessionStatus): void {
  if (s.state === 'connected') {
    say(`Connected${s.hostMasked ? ` to ${s.hostMasked}` : ''}. Studio can read from this tab until you disconnect.`, 'ok');
    connect.hidden = true;
    code.hidden = true;
    $('code-label').hidden = true;
    disconnect.hidden = false;
  } else if (s.state === 'ended') {
    say(`The session ended (${s.endedReason ?? 'disconnected'}).`, 'error');
  }
}

async function init(): Promise<void> {
  const tabs = await chrome.tabs.query({ active: true, currentWindow: true });
  const tab = tabs[0];
  tabId = tab?.id ?? null;
  tabUrl = tab?.url;
  let host: string | null = null;
  try {
    host = tabUrl ? new URL(tabUrl).hostname : null;
  } catch {
    host = null;
  }
  const generic = host ? checkTab(tabUrl, host) : { ok: false as const, message: '' };
  tabHost.textContent = generic.ok && host ? maskHost(host) : 'Not a SharePoint Online page';
  detected.textContent = generic.ok ? 'SharePoint Online' : 'No';
  showStatus((await runtime.sendMessage({ type: 'status' })) as SessionStatus);
  refresh();
}

code.addEventListener('input', refresh);
$('cancel').addEventListener('click', () => window.close());
connect.addEventListener('click', () => {
  if (tabId === null) return;
  connect.disabled = true;
  say('Connecting…');
  void runtime.sendMessage({ type: 'connect', code: code.value.trim(), tabId }).then((r) => {
    const res = r as { ok: boolean; message?: string };
    code.value = ''; // the pairing code is not kept
    if (res.ok) void runtime.sendMessage({ type: 'status' }).then((s) => showStatus(s as SessionStatus));
    else {
      say(res.message ?? 'The connection failed.', 'error');
      connect.disabled = false;
    }
  });
});
disconnect.addEventListener('click', () => {
  void runtime.sendMessage({ type: 'disconnect' }).then(() => {
    say('Disconnected.', 'ok');
    disconnect.hidden = true;
  });
});
void init();
