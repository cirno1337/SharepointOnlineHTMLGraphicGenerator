# SharePoint List LiveData: research plan (M7, not started)

Microsoft documents that HTML Pages support live data from SharePoint lists and Excel, but the **authoring and runtime contract is undocumented**. The Excel contract Studio uses (`docs/research/live-excel-contract-observed.md`) was observed for Excel only. **Nothing from it may be assumed for lists.** Studio therefore exports no list binding; `SHAREPOINT_LIST_LIVE_PROVIDER` is a disabled placeholder (`capability: unsupported`) and a test asserts the exporter never mentions it.

## Plan (each consequential step needs separate tenant approval)
1. Use an authorized **synthetic** list (no business data). Ask Copilot to create an HTML page that shows it as live data.
2. Read the generated file: manifest fields, source identifier, the `__LD_RESULTS__` key, `format`, `content`, `metadata`, error shape.
3. Upload a copy; then a minimal manifest (one variable at a time, as LD-01).
4. Check permission behavior with TEST_VIEWER (page yes, list no / list yes) as in LD-07, including sharing-link side effects.
5. Check refresh behavior and edit-mode behavior.
6. Only then design a runtime and selector, with the same evidence classes (`TENANT_OBSERVED_ONCE`, ...) and labelled experimental.
Out of scope until evidence exists: any exported live-list runtime, list manifests, REST/Graph calls from the page (unsupported).
