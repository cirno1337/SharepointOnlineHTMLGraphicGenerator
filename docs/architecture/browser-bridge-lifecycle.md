# Browser Bridge: MV3 service-worker lifecycle (M4.1)

Finding B1 (2026-11-29, real Edge): about 30 s after "Connect current tab" with no extension event, Edge suspended the service worker. Its in-memory session was gone, Studio kept showing "Connected" for up to 45 s, and the next job ended with "The request timed out." Nothing was read or exposed.

## Root cause
Chrome's documented lifecycle (developer.chrome.com, "The extension service worker lifecycle", read 2026-11-29): a worker is terminated after 30 s of inactivity, where only events and extension API calls reset the timer, and also when a `fetch()` response takes more than 30 s. The extension's long poll to the companion is a plain `fetch`, so it never counted as activity. Two consequences:
1. **State loss.** The session (pairing code, nonce, tab id, request counter, verifier) lived in worker globals.
2. **No wake channel.** Nothing can wake the worker when Studio wants work: the extension has no content scripts, no `externally_connectable`, no alarms. The only event the manifest allows is the user clicking the action (popup).

Studio's stale "Connected" came from the broker's 45 s `EXTENSION_SEEN_MS` window.

Worker suspension is treated as normal MV3 behavior. Nothing in M4.1 keeps the worker alive.

## Phase 1: state table

| State | Owner | Persisted before M4.1 | Sensitive | Needed after worker restart | Category |
|---|---|---|---|---|---|
| Pairing id | companion (issued), Studio, worker | no (memory only) | low (identifier, useless without the nonce) | yes | COMPANION_AUTHORITATIVE / RECONSTRUCTABLE (from a reconnect code) |
| Pairing nonce (HMAC secret) | companion, Studio; worker during epoch 1 | no | **high** | no: a resumed epoch uses a derived key | MUST_NOT_PERSIST |
| Companion port | companion; in every code | no | low | yes | RECONSTRUCTABLE (from the reconnect code) |
| Companion session (broker) | companion | no | medium | yes, it survives the worker | COMPANION_AUTHORITATIVE |
| Studio origin | companion (pinned), Studio | no | low | no (not the worker's) | STUDIO_AUTHORITATIVE |
| Extension origin pin | companion | no | medium | yes: reconnect only from the pinned origin | COMPANION_AUTHORITATIVE |
| SharePoint host | companion (bound), codes, Studio | no | low (shown masked) | yes | COMPANION_AUTHORITATIVE / RECONSTRUCTABLE |
| Connected tab id | worker | no | low | yes | EPHEMERAL_WORKER: re-bound by the popup click |
| `activeTab` grant | browser (per tab) | n/a | medium | yes | EPHEMERAL (browser); a reconnect click grants it again |
| Worker request counter | worker; last seen id per verifier on the companion | no | low | no: a new epoch starts at 1 under a new key | EPHEMERAL_WORKER |
| Worker epoch | companion | n/a (new) | low | n/a | COMPANION_AUTHORITATIVE |
| Studio request counter | Studio, companion's Studio verifier | no | low | unaffected | STUDIO_AUTHORITATIVE |
| Epoch key (resumed epochs) | companion, Studio (derivable), worker | n/a (new) | high for its epoch only | yes | EXTENSION_SESSION (memory only) |
| Resume salt (reconnect challenge) | companion | n/a (new) | medium (single use, 2 to 10 min) | consumed by the reconnect | COMPANION_AUTHORITATIVE |
| Last extension contact | companion broker | no | low | yes | COMPANION_AUTHORITATIVE |
| Pending job | companion broker | no | medium (a read request) | no: failed fast when the worker is gone | COMPANION_AUTHORITATIVE |
| Session start, idle and absolute expiry | companion broker | no | low | yes | COMPANION_AUTHORITATIVE |
| Pairing window | companion | no | low | no | COMPANION_AUTHORITATIVE |
| SharePoint cookies, tokens, list content, sample rows | never held by the bridge | no | high | no | MUST_NOT_PERSIST |

## Phase 2: designs compared

| Design | What it needs | Security | UX | Verdict |
|---|---|---|---|---|
| **A. Stateless worker, companion authoritative, automatic resume** | A wake event when Studio asks for work, and a credential on wake | Fine if the credential is safe | Best (no click) | **Not possible with the approved manifest**: no event wakes the worker (no `externally_connectable`, content scripts or alarms), and a fresh worker knows neither the port nor a key. |
| **B. Minimal persisted session (`chrome.storage.session`)** | The `storage` permission (the Chrome storage API reference says to declare `"storage"` for every area). Session storage is memory-only, cleared on browser restart and on extension reload, disable or update, and not exposed to content scripts by default (`TRUSTED_CONTEXTS`). | Acceptable for a derived, per-epoch key (never cookies, tokens or rows) | Still needs a wake channel for "no click" resume: B alone only helps when the user opens the popup | **Not chosen**: a new permission, and it does not remove the click without a second manifest change (a wake channel). IndexedDB/CacheStorage would avoid the permission but write a bearer secret to disk: rejected. |
| **C. Explicit, fast reconnect (chosen)** | No manifest change | Companion stays the authority; a resumed worker proves the relationship with a one-time challenge; the pairing nonce never leaves Studio or the companion again | Detected at once; one reconnect code, the extension icon, paste, Connect. No companion restart, no new pairing, previews and lists stay | **Chosen**: the smallest reliable design under the approved manifest. |

Future option, needs approval and a new audit: B (`storage`) plus a wake channel (`externally_connectable` matching the Studio localhost origin, so Studio can message the extension on Load lists). That would allow AUTO_RESUMED. Not implemented.

## Phase 3: reconnect protocol (worker epochs)
1. The worker is gone. The broker notices at once when the held poll's connection closes, or within the 3 s liveness grace (`LIVENESS_GRACE_MS`). Studio's 3 s status poll then shows **PAUSED**.
2. Studio sends a signed `reconnect` request (a new Studio operation). The companion accepts it only while the extension is pinned and paused (409 `extension-connected` when live, 409 `extension-not-connected` before the first connect). It issues one random 16-byte salt valid for the pairing window (`--pairing-minutes`, default 2). A newer salt replaces an older one.
3. Studio derives `epochKey = HMAC(pairingNonce, ["resume", pairingId, salt])` and shows `r.<salt>.<pairingId>.<epochKey>.<port>.<host>`. The code never contains the pairing nonce.
4. The user clicks the extension on the SharePoint tab (a fresh `activeTab` grant), pastes the code and clicks Connect current tab. The new worker validates the tab against the host before anything else, then sends a connect signed with `epochKey` and carrying the salt.
5. The companion claims the salt synchronously (a concurrent connect with the same code finds nothing), derives the key, verifies the MAC with a new verifier (request ids from 1), and on success starts epoch N+1. The salt is consumed for good. A refused attempt (bad MAC) restores the salt so the user's code still works. The companion's signed answers use the epoch key from then on.
6. Old-epoch traffic (the pairing nonce or an older key) fails the MAC. The original pairing code is refused as a replay, and the popup points to the reconnect code. Reconnect is impossible after the session ended (idle, maximum length, Disconnect), from another extension origin, or with an expired, used or replaced code.

## Phase 4: Studio connection states
`CONNECTING` (paired, waiting for the extension), `CONNECTED` (the companion saw liveness within 3 s or a poll is held), `PAUSED` (worker gone; reads fail at once with "Edge paused the SharePoint connection. Click the extension on the SharePoint tab to reconnect."), `RECONNECTING` (a reconnect code is outstanding), `DISCONNECTED`, `EXPIRED`, `ERROR` (the session display is cleared with the error message). A job submitted while paused fails immediately (`extension-paused`). A job queued in the last moment before the worker died fails within `PICKUP_GRACE_MS` (3 s) instead of the 30 s job timeout. Studio never wakes the extension to keep a status: the status poll only asks the companion.

## Phase 5: `activeTab`
Design C needs no `activeTab` grant to survive a worker restart: every reconnect is a click on the action on the SharePoint tab, which grants `activeTab` again, and the new worker re-validates the tab URL against the bound host before any request (tested: another tenant, a lookalike host, navigation after reconnect). `activeTab` cannot be simulated outside a browser, so the local tests cover the URL checks only. U3, whether one grant outlives a worker restart, would matter only for an automatic resume (design A or B with a wake channel), and stays PARTLY VERIFIED. No host permission was added. If a future automatic resume needs it, the narrowest candidate is `optional_host_permissions` for the exact tenant host, requested at connect time, and only after approval.

## B2: negotiated timing
The companion's status carries `idleMs` and `maxMs`; Studio shows "idle timeout 30 minutes, 8 hours maximum" from them, and the generic error texts no longer state fixed lengths. The "Pairing code (valid 2 minutes)" labels became "Pairing code". The countdown already comes from `pairingExpiresAt`. Invalid `--session-hours` and `--pairing-minutes` values are still refused by the companion CLI (unchanged `limit()`).

## Controlled Edge validation (2026-11-29)
M4.1-RB-01 passed in Edge: PAUSED about 30 s after the last operation (matching the documented idle termination), fast failure in at most about 0.1 s, reconnect without a companion restart across three worker restarts (about 30 s, 2 min and 5 min idle), and schema reads after each reconnect. Details: `docs/testing/browser-bridge-test.md`. B1 is RESOLVED_IN_CONTROLLED_EDGE_TEST with the explicit reconnect design; the remaining friction is UX1 (manual reconnect), which only an approved automatic-resume design could remove.
