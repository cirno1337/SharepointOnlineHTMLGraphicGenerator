# Browser Bridge (M4 prototype)

Status 2026-11-27: **unpacked development extension built and tested locally; not installed, not published, no tenant request made by the implementation.** Readiness: see `docs/audits/browser-bridge-security-audit.md`.

## Flow
```
SharePoint tab (user opened it, signed in)        user clicks the extension -> activeTab grant for THAT tab
   ^ one same-origin GET, allow-listed relative path, session credentials of the tab (never read by us)
   | (injected function, isolated world; minimizes inside the tab)
Extension service worker  --- signed long poll / signed delivery, credentials omitted --->  Companion (127.0.0.1)
                                                                                                   ^
Studio (http://localhost:<port>)  --- signed request, exact Origin, 16 KB control messages ---------+
```
Studio never receives raw SharePoint responses, headers, cookies or tokens: only the minimized, schema-validated result.

## Components
- **Studio** (`src/core/connectors/bridge/relayClient.ts`, `connector.ts`, Data Sources panel): `RelayTransport` sends one typed job at a time (`LISTS`, `LIST_METADATA`, `LIST_FIELDS`, `LIST_ITEMS_PREVIEW`, and since 2026-11-30 `REGIONAL_SETTINGS` and `TIME_ZONE`). The plan path comes from the existing `restPlan`; `BridgeConnector` still runs `assertReadOnlyRelativeGet`.
- **Companion** (`companion/server.ts`, `src/core/bridge/broker.ts`): loopback only; `/v1/bridge/status|job|disconnect` for Studio, `/v1/bridge/connect|poll|deliver|disconnect` for the extension. Re-validates the job and the result, enforces session lifetime.
- **Extension** (`browser-bridge-extension/`): see its README. Popup (masked host, what will happen, Cancel / Connect current tab), service worker, one injected function.
- **One policy**: `src/core/bridge/allowlist.ts` (four anchored GET shapes, op-to-shape binding, `toSameOriginPath`) is imported by Studio, companion and extension; a test fails if a second definition appears.

## Pairing and sessions
`<pairingId>.<nonce>.<port>.<host>` printed by the companion (2 minutes to establish). Both Studio and the extension sign every request: HMAC-SHA-256 over pairing id, monotonic request id, expiry (30 s), operation, host, origin and payload hash, keyed by the nonce. The companion's answers to the extension are signed too, so a fake companion on the port cannot feed it work. The extension origin (`chrome-extension://<32 a-p>`) is pinned by the first correctly signed `connect`. Replays, wrong origin/host/operation, expired or oversized messages are rejected. The code is cleared from the input after use and held in memory only (Studio, popup session, companion).
Lifetime (audit finding F11, resolved): idle 30 min, absolute 2 h, explicit Disconnect (Studio or popup); after the end every route answers 410 and nothing restarts; the companion exits within seconds of the end, or after 30 minutes unpaired. "Companion stops when Studio exits" is covered by the idle timeout only: a closing page cannot reliably sign a last request.

## Minimization (inside the tab, then validated twice more)
Lists: title, id, item count, hidden, base template, root folder path. Fields: only normalization properties; `SchemaXml` is replaced by a synthesized `<Field Decimals Format ResultType Percentage/>`; column-formatting JSON is never read; choices capped. Items: only the requested columns plus `Id`/`ID`; at most 25 rows leave the tab (a 26th is requested and discarded there, setting `truncated`); people become `{Title}`, lookups `{displayValue, hasId}`; every other object (URL, location, taxonomy, unknown) becomes empty; strings capped at 2000 characters; prototype keys dropped. Caps: raw 5 MB, minimized 1 MB, lists 500, fields 500, 25 rows, control messages 16 KB.

## Failure states
Companion not running or unreachable; no pairing or wrong host; pairing expired or replayed; extension not connected; tab on another site, lookalike, credentials-in-URL or navigated away (no injection); SharePoint session expired (401 or redirect); 403/404; timeout (30 s, no retry); malformed JSON; oversized response; sample denied after schema allowed (schema kept); session ended; Studio or extension restarted (a new pairing is required); browser closed. Nothing retries indefinitely: the extension ends after 3 consecutive failures; Studio polls the companion status every 3 s only while paired.

## Known limits
- The service worker is memory-only: if the browser suspends it, the session ends and the user connects again (to be confirmed in manual testing).
- Not transferred in this prototype: URL, image, location and taxonomy values (they arrive empty); UNVERIFIED_IN_TENANT item shapes remain unverified.
- One Studio page per pairing (a second page is refused as a replay).
- National-cloud hosts parse, but the manifest has no site access at all, so they behave the same (activeTab only).


## M5 note
Page components consume the same minimized, validated preview rows the bridge already delivers; the bridge itself is unchanged. Disconnect or a session end marks previews expired (components keep their configuration and show "Preview data is no longer available.").

## Longer windows for manual testing
Defaults are unchanged (pairing 2 minutes, session 2 hours, idle 30 minutes). The companion accepts `--pairing-minutes <1..10>` and `--session-hours <1..8>` as an explicit opt-in; the extension's own hard ceiling is 8 hours and the companion enforces the chosen length. Idle stays 30 minutes (an open Studio page counts as activity).

## REGIONAL_SETTINGS and TIME_ZONE (approved 2026-11-30, D-038)
Two read-only operations with FIXED plan paths (nothing in them is user-controlled), in the same central allow-list (`src/core/bridge/allowlist.ts`), with the same same-origin path construction, GET-only reader, SharePoint tab host check, companion authentication (signed as `schema`), size limits and diagnostics sanitization:
- `REGIONAL_SETTINGS`: `GET /_api/web/RegionalSettings?$select=LocaleId,DateFormat,DateSeparator,TimeSeparator,Time24,DecimalSeparator,ThousandSeparator,DigitGrouping,NegativeSign`
- `TIME_ZONE`: `GET /_api/web/RegionalSettings/TimeZone?$select=Id,Description,Information`

The injected reader keeps only those properties (integers in range, separators of 1 to 3 characters, the time zone description capped at 120 characters and Bias/StandardBias/DaylightBias); the companion and Studio re-validate with strict schemas that refuse any other property. No current user, UPN, installed languages, time zone list or raw response leaves the tab. The extension manifest is unchanged (`activeTab`, `scripting`, `http://127.0.0.1/*`). Studio calls both when it loads a list schema through the Edge session; a failure never blocks the schema.

## SITE_PAGES (approved 2026-12-07, D-049)
One read-only operation for the editor's same-site link suggestions, in the same allow-list, with the same reader, tab host check, companion signing (`schema`), size limits and diagnostics sanitization:
- `SITE_PAGES`: `GET /_api/web/lists(guid'<GUID>')/items?$select=Title,FileRef,FSObjType&$top=200`; Studio plans it only for a list that the `LISTS` result reports as a visible Site Pages library (`BaseTemplate === 119`).

The injected reader keeps files only (`FSObjType === 0`) whose `FileRef` is a server-relative `.aspx` or `.html` path (case-insensitive) (no `//`, `\`, `?`, `#`, `.`/`..` segments, `%2e%2e`/`%2f`/`%5c` or control characters, at most 400 characters) and their `Title`; every other property (Author, Editor, ids, dates) stays in the tab. The wire schema is strict, so an Author/Editor key is refused, not dropped. Document libraries come from the existing `LISTS` result (`BaseTemplate` 101, not hidden) and link to their default view `<RootFolder.ServerRelativeUrl>/Forms/AllItems.aspx`; library root URLs and the Site Pages (119) root are never suggested. Suggestions live in React state only (a `<datalist>` on the link fields), are cleared on disconnect and are never saved or exported. The extension manifest is unchanged. The extension must be rebuilt (`npm run bridge:build`) and reloaded to get the new reader.

`SITE_THEME` (D-050) was **not added**: the GET probe on the test site found no documented GET that returns a modern theme's `themePrimary` (see `docs/testing/v0.7-tenant-validation.md`). The accent stays a manual hex entry.
