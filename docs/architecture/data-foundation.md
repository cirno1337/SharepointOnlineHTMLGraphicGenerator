# Data foundation (design time)

Status 2026-11-27: M0 to M2 implemented, M3 vertical slice implemented and tested against a fake runner, M4 architecture and security tests only, M5 partly (explorer UI), M6 and M7 not started. Everything here is **design time**: exported HTML never calls SharePoint, Microsoft Graph or any API, and no connector state or sample data reaches an export (a byte-identity test proves it).

## Layers
```
URL or file --> connector (read-only, delegated access) --> native schema/items
                                      |
                                      v
      src/core/sharepoint  (URL parser, native types, mapping, system-field policy, normalisation)
                                      |
                                      v
      src/core/data        (StudioField/StudioDataSetSchema, DataSource, transforms, suggestions, .sphs-schema.json, diagnostics)
                                      |
                                      v
      src/editor/DataSourcesPanel      (schema grid, overrides, memory-only samples, suggestions)
```
- `src/core/data/types.ts`: Zod schemas for `StudioField`, `StudioDataSetSchema`, `DataSource` (what a project stores: schema + user choices, never rows). Internal names are validated (no prototype keys).
- `src/core/sharepoint/native.ts`: tolerant native reader, explicit native -> Studio type mapping, system-field list, item normalisation. Prefers `TypeAsString`, falls back to `FieldTypeKind` (enumeration verified, see `docs/research/sharepoint-list-discovery.md`).
- `src/core/data/transform.ts`: type-aware filters (AND), stable sort (up to 3 keys), aggregations, grouping (choice, boolean, text, person, UTC date buckets). No eval, no dynamic functions.
- `src/core/data/suggest.ts`: deterministic rules that name themselves; nothing is created automatically.
- `src/core/data/schemaFile.ts`: `.sphs-schema.json` (Zod, 1 MB limit, prototype keys, executable content, tokens, sharing links and e-mail addresses rejected; unknown future versions refused).
- `src/core/data/listLiveProvider.ts`: a **disabled** placeholder; list LiveData is research only (M7).

## Native -> Studio type mapping
| SharePoint (`TypeAsString`) | Studio | Notes |
|---|---|---|
| Text | text | |
| Note | long-text | rich text (or any value that looks like HTML) is flattened to plain text; warning |
| Number | number | |
| Integer | number (0 decimals) | |
| Counter | counter | |
| Currency | currency | locale id kept |
| Boolean | boolean | |
| DateTime | date / datetime | from `DisplayFormat` or schema XML `Format`; unknown format -> datetime + warning; always a UTC caveat warning |
| Choice | choice (multi-choice when multiple) | choices kept |
| MultiChoice / GridChoice | multi-choice | |
| User / UserMulti | person / multi-person | display name only |
| Lookup / LookupMulti | lookup / multi-lookup | list id masked; no recursive crawl |
| URL | url (image when the format says so) | only https values kept |
| Image / Thumbnail | image | |
| Attachments | attachments | never loaded; excluded by default |
| Location / Geolocation | location | |
| TaxonomyFieldType(+Multi) | taxonomy | term set id masked |
| Calculated | result type only | formula never reproduced; unknown result -> unknown |
| Computed and anything else | unknown | warning; excluded by default |
Column formatting JSON is never read, interpreted or reproduced.

## System field policy
Excluded by default (and hidden unless "Show system fields (advanced)" is ticked): hidden fields, the explicit list in `SYSTEM_FIELD_NAMES` (permission masks, compliance, moderation, file-system, UI version, checkout, workflow internals ...), unsupported types and attachments. Even when shown, a system field is not included unless the user ticks it. Person fields keep display names only: no login, e-mail or avatar.

## Data minimisation
- Persisted in the project: connector kind, profile alias, site alias, list title, optional server-relative list path and masked list id, the normalized schema, include/override choices and accepted/rejected suggestion ids. Saving asks for confirmation because these identifiers may be tenant-sensitive.
- Never persisted: sample rows, identities, tokens, cookies, UPNs.
- Samples: memory only, at most 50 rows (default 25), selected fields only, shown as plain text, discarded on replace/clear/close. "Schema only" is the default path: reading rows is a separate button that first lists the fields it will read.

## Compatibility
`page.dataSources` defaults to `[]`: existing projects load unchanged. Exporter and validator ignore data sources; `tests/data-core.test.ts` and `tests/data-integration.test.ts` assert a byte-identical export with and without them.


## M5: data-bound components (2026-11-27)
```
connector -> StudioDataSet (schema + memory-only rows in App state)
   -> binding {dataSourceId, fields, filters, sorts, mode}
   -> resolveData: filter -> sort -> (aggregate | group) -> view model
   -> renderDataComponent (escaped HTML): editor canvas, wizard preview, export
```
`src/core/data/binding.ts` (schemas, valid aggregations and operators), `viewModel.ts` (states and view models), `snapshot.ts` (confirmed copy and summary), `drafts.ts` (starting points and suggestion mapping), `src/core/export/renderData.ts` (HTML). Editor target shows preview rows; any other target shows placeholders for design-preview components and rows only from a confirmed snapshot. See `docs/audits/data-bound-components-audit.md` and D-030.
