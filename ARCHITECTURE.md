# Architecture

Single package, three zones that never mix:

1. **Editor (design time)**: `src/editor` (React). Imports from `src/core`. Hosts the Data Sources panel and the optional discovery connectors.
2. **Core (pure)**: `src/core`
   - `export/`, `validate.ts`, `livedata/`: produce and validate the exported HTML. They import nothing from `connectors`, `bridge`, `data` or `sharepoint` (a test scans for it).
   - `excel/`: local import, snapshot bindings and refresh.
   - `data/`, `sharepoint/`: provider-neutral data model, URL parser, native schema mapping, transforms, suggestions, schema files, diagnostics.
   - `connectors/`, `bridge/`: connector interface, CLI connector and typed operation layer, schema import, Browser Bridge connector and protocol (architecture and mock).
3. **Local companion (design time, optional)**: `companion/` (Node). Loopback-only HTTP service that runs allow-listed CLI operations for Studio after a signed, short-lived pairing.

The exported page is a static HTML string (Static Safe) or, experimentally, an Interactive Safe page with Studio's own inline runtime and a manifest for the SharePoint host's LiveData. It never contains editor, connector, companion, bridge or sample data. See `docs/architecture/data-foundation.md`, `docs/architecture/sharepoint-discovery-connectors.md` and `DECISIONS.md` (D-022 to D-026).
