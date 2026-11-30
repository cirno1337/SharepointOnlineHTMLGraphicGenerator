@'
# SharePoint HTML Studio: Autonomous Agent Handoff

## 1. Mission

SharePoint HTML Studio is a visual, low-code authoring environment for the new
SharePoint Online HTML Pages capability.

The product should let a technically capable Microsoft 365 user:

1. visually build a professional HTML Page;
2. connect to Excel or SharePoint Lists;
3. design tables, KPIs, cards, charts and interactive experiences;
4. preview responsive and accessible output;
5. validate the page against SharePoint HTML Page limitations;
6. export deterministic self-contained HTML suitable for SharePoint Site Pages.

This is NOT a generic website builder.

The output target is specifically SharePoint Online HTML Pages.

---

## 2. Branch to use

Base all work on:

`feature/data-foundation`

Do NOT start from `main`.

Create your own working branch from it, preferably:

`agent/technical-preview-v0.5`

---

## 3. Evidence discipline

Always distinguish:

- MICROSOFT_DOCUMENTED
- TENANT_OBSERVED_ONCE
- TENANT_OBSERVED_REPRODUCED
- LOCALLY_IMPLEMENTED
- LOCALLY_TESTED
- TENANT_VALIDATED_ONCE
- BLOCKED
- UNKNOWN

Local tests are NOT tenant validation.

Do not present an undocumented observed SharePoint runtime contract as a
supported Microsoft API.

---

## 4. Current baseline

At handoff:

- branch: `feature/data-foundation`
- known baseline HEAD before handoff docs: `9a0500e`
- TypeScript: PASS
- ESLint: PASS
- unit tests: 557/557 PASS
- Browser Bridge tests: 78/78 PASS
- Playwright: 45/45 PASS
- build: PASS
- Browser Bridge build: PASS
- axe checks exercised by Playwright: PASS

Playwright requires its managed Chromium installation.

---

## 5. Major implemented capabilities

### Authoring

- typed visual component model
- canvas preview
- inspector/property editing
- project save/reopen
- validation
- templates
- responsive-aware components

### Export modes

#### Static Safe

No JavaScript runtime unless required by supported components.

#### Interactive Safe

Self-contained inline runtime appropriate to SharePoint HTML Pages.

Exported HTML must not depend on the Studio application.

### Excel

- local workbook import
- ExcelJS-based design-time parsing
- snapshot binding
- refresh/re-import workflow
- experimental SharePoint Excel LiveData
- tenant validation performed
- permission isolation tested once

### SharePoint Lists

- Browser Bridge design-time discovery
- schema discovery
- limited sample preview
- provider-neutral StudioDataSet
- SharePoint List snapshot mode
- experimental SharePoint List LiveData
- Table/KPI/Cards/Interactive Table
- Chart page component
- regional LiveData interpretation
- permission isolation tested once
- zero-data-at-rest validated

### Components

Includes at least:

- heading/text/callout
- KPI
- table
- data table
- data cards
- interactive data table
- data chart
- standard layout/content components already present in the repository

Inspect current code before assuming the complete list.

---

## 6. Browser Bridge

Browser Bridge lets Studio use an already authenticated SharePoint Edge tab
for design-time discovery.

Approved extension permission model:

- `activeTab`
- `scripting`
- `http://127.0.0.1/*`

Do NOT add extension permissions without explicit human approval.

In particular, do NOT add:

- cookies
- history
- webRequest
- webRequestBlocking
- broad tabs
- storage
- nativeMessaging
- broad `*.sharepoint.com` host access

The current explicit reconnect design intentionally avoids extra permissions.

Browser Bridge requests are:

- explicit-user initiated;
- same-origin;
- GET-only;
- centrally allow-listed;
- minimized before data leaves the SharePoint tab.

Never introduce a generic REST executor.

---

## 7. Browser Bridge lifecycle

Manifest V3 service workers may be suspended.

The project already implements the validated controlled solution:

- companion remains session authority;
- Studio exposes CONNECTED / PAUSED / RECONNECTING / DISCONNECTED states;
- a paused worker causes fast failure instead of a long timeout;
- user can create a reconnect code;
- clicking the extension gives a fresh `activeTab` grant;
- new worker epoch gets new cryptographic state;
- old epoch traffic is rejected;
- no new extension permissions were required.

Do not replace this with timers or artificial worker keep-alive.

---

## 8. SharePoint HTML Page runtime boundary

Exported HTML must NOT contain design-time connector logic.

Never introduce into exported HTML:

- Browser Bridge
- localhost calls
- CLI invocation
- arbitrary SharePoint REST
- Microsoft Graph
- arbitrary fetch/XHR
- cookies
- bearer tokens
- authentication state

Runtime dynamic data must use:

1. explicit static Snapshot data; or
2. the experimentally observed SharePoint HTML Page LiveData host mechanism.

Microsoft documentation confirms HTML Pages support live Lists/Excel and block
arbitrary outbound API requests. Concrete LiveData contracts below are
observed and undocumented.

---

## 9. Excel LiveData

Observed experimental contract exists in the repository.

Do not redesign it without reading existing implementation, tests, research
and DECISIONS.

Important historical finding:

Excel LiveData host content may trim worksheet coordinates.

Therefore positional A1 semantics must not be reintroduced for live Excel
without new evidence.

Existing semantic selectors must remain compatible.

---

## 10. SharePoint List LiveData

Status:

- contract: TENANT_OBSERVED_ONCE
- provider local: LOCALLY_TESTED
- provider tenant: TENANT_VALIDATED_ONCE
- product status: EXPERIMENTAL_WORKING_FEATURE
- default enabled: NO

Enabled experimentally with:

`VITE_EXPERIMENTAL_LIST_LIVE=true`

Observed manifest minimum:

```json
{
  "kind": "list",
  "spItemUrl": "list:<webUrl>/<listId>",
  "webUrl": "<webUrl>",
  "listId": "<listId>"
}

Do not add unverified manifest fields.
Observed host lookup:
window.__LD_RESULTS__[spItemUrl]
Observed result format:
rows
Observed content is JSON shaped approximately as:
{
  "headers": ["InternalNameA", "InternalNameB"],
  "rows": [
    ["valueA", "valueB"]
  ]
}
Headers are SharePoint internal column names.
Values arrive as rendered strings rather than reliable invariant typed values.
Concrete contract is undocumented.
11. SharePoint List permission evidence
A controlled same-user test was performed.
Observed once:
Case C
HTML page: accessible
source list: denied
live list rows: not delivered
Case B
same HTML page: accessible
same list: Read granted
LiveData: delivered
After restoration:
page denied again
list denied again
permissions restored to baseline
Classification:
TENANT_OBSERVED_ONCE
Do not generalize this into Microsoft-documented authorization behavior.
12. ZERO_DATA_AT_REST
This is a release-blocking product invariant.
Live mode
Generated HTML/project must contain ZERO source item rows.
Live mode MAY persist:
source identity required by manifest
selected internal field names
minimal schema facts
component configuration
static filter/configuration values
transforms
design/layout
runtime code
regional profile metadata
Live mode MUST NOT persist:
Browser Bridge preview rows
SharePoint item values
Excel/list LiveData responses
cached runtime rows
person values originating from rows
raw __LD_RESULTS__
authentication information
Snapshot mode
Snapshot is intentionally different.
It may embed selected rows only after explicit informed confirmation.
Never weaken ZERO_DATA_AT_REST.
Dedicated regression tests exist.
13. Data projection
SharePoint may deliver more fields to the HTML Page runtime than components display.
The product assumption is:
A viewer of a Live SharePoint List page is expected to be allowed to read the source list.
Therefore host delivery of additional readable fields into runtime memory is not by itself considered a confidentiality blocker.
However Studio MUST default-deny projection before component processing.
Projection exists for:
component isolation
deterministic bindings
schema correctness
processing minimization
preventing accidental rendering/logging
Do not claim projection prevents SharePoint from delivering fields.
14. Regional LiveData
Regional conversion and automatic regional profile support are implemented locally.
Observed once:
DateTime rendered as regional strings
Number may contain regional thousands/decimal separators
Boolean may be rendered labels such as Yes/No
Person observed as display-name text
some Lookup values observed as id;#display
The parser is intentionally conservative.
Unknown/ambiguous values remain text.
Do not guess locale.
Site timezone metadata is stored separately from:
liveDataTimeZoneSemantics
which remains unknown unless tenant evidence establishes otherwise.
Automatic Browser Bridge operations exist for:
REGIONAL_SETTINGS
TIME_ZONE
They require controlled tenant validation later.
15. Source data model
Use the provider-neutral data architecture.
Core concepts include:
StudioDataSet
StudioField
StudioRecord
provider/source configuration
transforms
filters
sorts
aggregations
Do not create a second parallel model for SharePoint-specific components.
Data-bound components should consume normalized Studio data.
16. Data component principles
Data Table, KPI, Cards, Interactive Table and Chart should all use shared data and transform infrastructure.
Do not duplicate filtering or aggregation logic per component.
Component errors must be isolated.
A broken component must not crash unrelated components.
All user/source values must be rendered as inert text.
No innerHTML for source values.
17. Chart
dataChart is a real page component.
Current chart foundation supports:
bar
line
doughnut
bounded grouping
count/aggregate scenarios
accessible SVG
textual summary/data table
date grouping
safe text-node rendering
Inspect current implementation and tests before extending it.
18. Current regional validation status
Automatic RegionalSettings discovery is:
LOCALLY_IMPLEMENTED LOCALLY_TESTED
but still requires controlled real-browser tenant validation.
Do NOT mark it TENANT_VALIDATED.
This validation will be performed later by Claude Code / the human operator.
19. Real tenant information
NEVER add real tenant information to the repository.
Prohibited examples:
actual SharePoint host names
actual site names
actual list names
real GUIDs
UPN/email identities
item values
sharing links
pairing/reconnect codes
raw tenant HTML
cookies/tokens
raw LiveData payloads
Synthetic:
contoso
fabrikam
example.com
fake GUIDs
are acceptable.
20. Autonomous agent scope
You MAY:
implement local product features
improve UI/UX
add components
refactor
add synthetic fixtures
write unit/integration/Playwright tests
improve accessibility
improve responsive behavior
improve performance
create templates
improve project lifecycle
audit security
update documentation
commit on your own feature branch
open a PR targeting feature/data-foundation
You MAY NOT:
access a real SharePoint tenant
perform permission changes
create sharing links
run real Browser Bridge tenant validation
invent tenant validation evidence
invent LiveData contracts
change extension permissions without explicit review
weaken ZERO_DATA_AT_REST
enable experimental LiveData by default
claim local behavior is tenant validated
call the application production-ready
21. Required reading before coding
Read:
CLAUDE.md
ARCHITECTURE.md
IMPLEMENTATION_STATUS.md
DECISIONS.md
this file
BACKLOG.md
Then inspect relevant files under:
docs/architecture
docs/security
docs/audits
docs/testing
docs/research
Do not rely solely on this summary.
22. Quality gates
Before and after material changes run the relevant project scripts.
Current full baseline includes:
PowerShell
npm run typecheck
npm run lint
npm test
npm run build
npm run bridge:typecheck
npm run bridge:lint
npm run bridge:test
npm run bridge:build
npx playwright test
At handoff baseline:
unit: 557 PASS
bridge: 78 PASS
Playwright: 45 PASS
Preserve and run:
axe/accessibility checks
runtime drift tests
ZERO_DATA_AT_REST tests
exported HTML boundary tests
identifier/secret scans
23. Review discipline
For every material task:
inspect current implementation
write/update tests
implement
run focused gates
perform adversarial review
fix findings
run broader gates
commit logically
Do not accumulate a giant unreviewed change.
24. Product target
Target milestone:
v0.5 Technical Preview
The goal is a polished, useful experimental application, not production GA.
Prioritize:
intuitive authoring
export clarity
responsive layouts
templates
dashboard generation
accessibility
reliability
project lifecycle
performance
Avoid additional reverse engineering unless required for a blocked product feature.
25. Handoff to human/Claude Code later
At the end of autonomous work, explicitly list:
local features completed
test counts
security findings
unresolved items
tenant tests required
manifest/permission changes proposed
migrations required
Claude Code/human operator will perform real SharePoint validation later. '@ | Set-Content -Encoding UTF8 .\AGENT_HANDOFF.md

