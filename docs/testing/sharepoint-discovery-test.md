# SharePoint discovery: test plan

## Automated (no tenant)
- `tests/data-url.test.ts` (URL parsing, the "Invalid base URL" regression class), `data-core.test.ts` (mapping, normalisation, transforms, suggestions, overrides, persistence, schema file, export boundary), `data-cli.test.ts` (allow-list, injection, runner, status, classification, connector), `data-companion.test.ts` (real HTTP companion), `data-bridge.test.ts` (pairing protocol, switching), `data-integration.test.ts` (mock bridge workflow, request allow-list), `data-diagnostics.test.ts`, `data-boundary.test.ts`, `data-audit.test.ts`.
- `e2e/data.spec.ts` (Playwright, real browser): URL parse and errors, schema import and grid, override, suggestions, save without samples, malicious/future schema files, offline behavior, byte-identical export, CLI companion connect (masked identity), schema-only then memory-only 25-row preview, diagnostics, access denied, signed out, wrong code, identity change confirmation, Browser Bridge shown as unavailable.
- Fixtures are synthetic (`tests/dataFixtures.ts`: reserved host `contoso.sharepoint.com`, fake GUIDs).

## Controlled tenant discovery (M6): requires approval
Only after the audit, with an **authorized synthetic list** (stop and ask if none exists), read-only, AUTHOR browser:
1. Real CLI: install `@pnp/cli-microsoft365` yourself, `m365 login`, `npm run companion -- --host <tenant>.sharepoint.com`, load the schema, read 25 rows. Compare every column's SharePoint type with list settings; record whether person/lookup values arrive as objects with `Title`; verify `--properties RootFolder/ServerRelativeUrl`; record the date-only behavior; confirm exit codes on 403 and 404.
2. REST property names (`Field` resource) and the GET form of the fields collection for the bridge request plan.
3. Record sanitized results in `docs/research/sharepoint-list-discovery.md` (no hosts, ids, names).
Not allowed without separate approval: creating a list, changing columns, adding data, changing permissions, generating a page from list LiveData, creating sharing links.
