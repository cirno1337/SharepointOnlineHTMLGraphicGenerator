# Threat model: SharePoint List LiveData (experimental)

Assets: list contents (all fields, including hidden, system and person fields), the viewer's access boundary, tenant identifiers (host, site path, list id), the page's integrity. Trust: the host-injected `__LD_RESULTS__` and every list value are untrusted text; the exported page is authored by Studio but can be edited by anyone with edit rights on the page.

**Product assumption (2026-11-30).** A viewer who may use a LiveData page may read the entire source list. Full-list delivery into that viewer's page runtime is therefore expected, not a confidentiality failure. The security boundaries are: (1) **data at rest**: Live mode HTML and projects contain zero list rows (Snapshot embeds rows only after explicit confirmation); (2) **viewer authorization**: a viewer who can open the page but cannot read the list must receive no LiveData (L2-PERM, release-blocking). Data in browser memory (host → `__LD_RESULTS__` → runtime → projection → transforms → rendering) is expected and acceptable.

**CONFIGURATION_VALUE vs ROW_DATA_VALUE.** Values the author types into the configuration (a filter "Status equals Open", a label, a prefix) are CONFIGURATION_VALUE: intentionally saved and exported, and identified as such in validation ("embeds configuration values in the page") and in the filter editor. Values that come from list items (row values, sample rows, person or lookup display values, previously received `__LD_RESULTS__`, cached live rows, hidden or system field values) are ROW_DATA_VALUE: never at rest in Live mode.

| Threat | Observed fact or assumption | Control | Residual |
|---|---|---|---|
| Full-list delivery into the viewer's runtime | TENANT_OBSERVED_ONCE: all 78 fields, all rows | Expected under the product assumption; audience warning for administrators; projection for component isolation; consumed results deleted; nothing logged | Inappropriate for pages whose audience may not read the whole list (administrator decision) |
| Row data at rest (export or project) | Live mode needs no rows at rest | ZERO_DATA_AT_REST suite; no snapshot or fallback rows for live components; `projectAtRest` on save and load | None known |
| Viewer without list access receives data | TENANT_OBSERVED_ONCE (L2-PERM 2026-11-30): page yes / list no gave no rows; list Read gave rows | Host delivery follows the viewer's list permission; Studio shows `NOT_DELIVERED` / `HOST_ACCESS_DENIED` / `NO_ROWS_DELIVERED`, never an empty list | One tenant, one run; reproduce before wider use |
| Item-level permissions bypassed | UNVERIFIED | none in Studio | Unknown until L2-PERM extension |
| Malicious field names (prototype keys, markup) | Headers are internal names | Strict internal-name regex, forbidden keys, duplicate refusal | None known |
| Malicious values (HTML, script, formulas, bidi) | Cells are strings | textContent only; escaped attribute JSON; values never evaluated | Formula text shown verbatim (not executed) |
| Payload or transform DoS | No platform limit known | Content, header, row, value and projected-cell limits; bounded rendering and categories | A 5 MB payload still parses in the frame |
| Wrong number/date interpretation | Formats UNOBSERVED | Strict invariant/ISO coercion; otherwise text plus warning; never 0/false/date by guess | Locale-formatted values stay text until L2-TYPES |
| Stale data presented as current | Refresh is a host reload; delay unknown | "Loaded from SharePoint at"; freshness hint; snapshot fallback labelled with its timestamp | Delay unknown (L2-FRESHNESS) |
| Identifier leakage | Manifest needs webUrl and listId | Only in manifest and project file; masked in diagnostics; warnings before export and in the form | Anyone who can read the page source sees the site and list id |
| Copilot sharing prompts | Copilot offers view-only links | Studio never creates or asks for links | Users of Copilot may still accept them |
| Contract change | Undocumented | Experimental flag, contract revision, format check, every failure is a state | Microsoft may change it anytime |
| Excel/List confusion | Same manifest array | Separate parsers and runtimes; entries validated by exact shape; index per component | None known |
| Modified export smuggling code | Page editable after upload | Validator accepts only Studio's exact runtimes and manifest shapes before export | Edits after upload are outside Studio's control |
