# Schema JSON import/export (`.sphs-schema.json`)

The offline path: no network, no identity, no items. A schema file is created from a data source with **Export schema** and read with **Import schema file**.

## Format (version 1)
`{ format: "sphs-schema", formatVersion: 1, provider: "sharepoint-list", sourceAlias, listTitle, listId (masked ref- value by default), schema (normalized StudioDataSetSchema: fields, native type names, choices, warnings), fieldSettings (include flags and display-type overrides), createdAt }`. No sample rows, credentials, UPNs, tokens or sharing links.

## Validation (`parseSchemaFile`)
Rejected with a clear message: empty or oversized input (over 1 MB), invalid JSON, a different `format`, a `formatVersion` newer than this Studio, more than 500 fields, internal names that are not letters/digits/`_ . $ -` or are `__proto__`/`constructor`/`prototype` (as key or value), nesting deeper than 12, strings that look executable (`<script`, `javascript:`, event handlers inside a tag, `<iframe`), token or signature shapes (JWT, Bearer, `access_token`, `?sig=`), sharing-link shapes and e-mail addresses. A real (unmasked) list id is accepted with a tenant-sensitivity warning. Migrations: none needed yet; the version check is the extension point.

## What it does and does not give
Types, choices, required/multiple/hidden flags and the user's choices for design and suggestions. It cannot preview rows and cannot reconnect: reading samples needs a live connector.
