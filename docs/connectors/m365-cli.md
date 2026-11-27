# CLI for Microsoft 365 connector

Package `@pnp/cli-microsoft365` (MIT; binary `m365`). Documentation read 2026-11-27: docs v12.0.0, repository main 12.1.0. Studio does **not** bundle the CLI and adds no dependency on it; license review is only needed if it were ever redistributed.

## Minimum version and requirements
- No `engines` field and no documented minimum Node version (**UNVERIFIED**); the README says the CLI is tested with Node.js 22 and 26. The commands below exist in the v12 docs. Studio probes with `m365 version` (`m365 --version` is not documented).
- The user installs and signs in themselves: `npm i -g @pnp/cli-microsoft365`, then `m365 login --authType deviceCode` (default) or `--authType browser`. Studio never runs login, never asks for a user name, password or secret, and never reads the CLI's connection files or token cache (`~/.cli-m365-connection.json`, `~/.cli-m365-all-connections.json`, OS credential store).

## Commands used (all `--output json`, all read-only)
| Operation | Command |
|---|---|
| version | `m365 version --output json` |
| status | `m365 status --output json` (prints `false` when signed out; otherwise `connectedAs`, `authType`, `appTenant`, ...; Studio keeps only a masked `connectedAs`) |
| web-get | `m365 spo web get --url <siteUrl> --output json` |
| lists | `m365 spo list list --webUrl <siteUrl> --properties Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl --output json` |
| list-get | `m365 spo list get --webUrl <siteUrl> --id <guid> --properties ... --output json` |
| fields | `m365 spo field list --webUrl <siteUrl> --listId <guid> --output json` |
| items-preview | `m365 spo listitem list --webUrl <siteUrl> --listId <guid> --fields a,b --pageSize <n> --pageNumber 0 --output json` |
Not used: `m365 request` (accepts any URL with a token; no host allow-list was found), `m365 login`, `m365 logout`, any `add`/`set`/`remove` command. Studio asks for `n+1` rows to know about truncation and never pages further (documented default page size is 5000 and "without paging it returns all items", so `--pageSize` and `--pageNumber 0` are always passed).

## Behavior and fallback
- Exit codes on error are not documented: non-zero, non-JSON, time-out (15 s) or output over 2 MB is a failure; the category comes from sanitised stderr (`cli-not-installed`, `cli-signed-out`, `conditional-access`, `access-denied`, `list-not-found`, `timeout`, `output-too-large`, ...). 403-like text always wins over not-found text.
- Person and lookup fields: how the CLI returns expanded values for them is **UNVERIFIED** (the normaliser accepts `Title`, `LookupValue`, `Label`, `DisplayName` or a plain string and otherwise yields no value). M6 compares against a real list.
- If the CLI is missing or signed out, Studio shows the guidance and the schema-import path stays available.
- Windows: the `m365.cmd` shim is started through a shell only after every argument matches `^[A-Za-z0-9_\-.,:/@~]+$`; site URLs containing percent-encoded characters (for example spaces) are therefore refused on Windows with a clear message. Use schema import or the future Browser Bridge for such sites.
- Real-environment status: `m365` is **not installed** in the development environment, so the slice was verified with a fake runner and fake spawn only. Acceptance for "schema and up to 50 items retrieved" against a real CLI is outstanding (M6).


## M6-A status: BLOCKED_BY_CLI_AUTH_SETUP (2026-11-27)
- CLI for Microsoft 365 **v12.0.0** was installed globally by the user; `m365 version` prints `"v12.0.0"`.
- Login was **not completed**. (1) `m365 login --authType deviceCode` prompted for an `appId`: v12 requires an Entra app registration ID unless one is defined elsewhere, and none was supplied. (2) The login then crashed with `Cannot find package '@azure/msal-node-extensions'`: that package is an **optional** dependency of the CLI (`optionalDependencies`, absent from the installed copy) that did not install under the Node 26.13.1 installation (npm warned that `prebuild-install` is deprecated, suggesting a native addon). Whether Node 22 would fix it is a **hypothesis, untested**.
- Not done, by decision: no app registration, client id, permission grant, admin consent, `m365 setup` or second CLI identity was created or requested; Node was not changed; the CLI token cache and connection files were not read; no tenant request was made through the CLI.
- Consequence: the CLI connector stays an **optional fallback**. It is verified only against the documented commands, a fake runner and a real local companion process. It must not become the preferred connector until a real M6-A succeeds. Open: real exit codes, real person/lookup output shapes, `--properties RootFolder/ServerRelativeUrl`, the Windows percent-encoding limitation.
