# Threat model: SharePoint List LiveData (experimental)

Assets: list contents (all fields, including hidden, system and person fields), the viewer's access boundary, tenant identifiers (host, site path, list id), the page's integrity. Trust: the host-injected `__LD_RESULTS__` and every list value are untrusted text; the exported page is authored by Studio but can be edited by anyone with edit rights on the page.

| Threat | Observed fact or assumption | Control | Residual |
|---|---|---|---|
| Over-delivery: unused sensitive fields reach the frame | TENANT_OBSERVED_ONCE: all 78 fields, all rows | Default-deny projection at read time; the config carries only needed fields; no raw result kept, logged or exposed; projection notice shown | The host still delivers them; anyone who edits the page can render them. Studio cannot prevent delivery. |
| Viewer without list access receives data | UNVERIFIED (L2-PERM pending) | Export blocked by the permission gate; `HOST_ACCESS_DENIED` state if the host denies | Unknown until L2-PERM |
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
