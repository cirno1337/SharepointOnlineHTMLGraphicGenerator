/**
 * SharePoint List LiveData: EXPERIMENTAL, observed once in one tenant (L1, 2026-11-29). Not a documented API.
 * See docs/research/sharepoint-list-livedata-observed.md. Every limit below is a Studio safety limit, NOT a
 * SharePoint limit (none is known).
 */
export const LIST_LIVE_CONTRACT_REVISION = 'observed-2026-11-list-r1';
export const LIST_LIVE_FORMAT = 'rows';
export const LIST_SPITEMURL_PREFIX = 'list:';

export const LIST_LIMITS = {
  maxContentChars: 5 * 1024 * 1024,
  maxHeaders: 500,
  maxRows: 5_000,
  maxValueChars: 20_000,
  /** Bound on projected cells (rows x approved fields) kept in memory. */
  maxProjectedCells: 250_000,
  maxHeaderChars: 128,
} as const;

/** Warnings, never refusals: SharePoint may apply undocumented limits long before these. */
export const LIST_VOLUME_WARNINGS = { rows: [500, 2_000], deliveredFields: 150, payloadShare: 0.8 } as const;

export const LIST_LIVE_WARNING =
  'Experimental: SharePoint List LiveData uses an undocumented HTML Pages runtime contract observed and validated once in one test tenant. It is not a documented API. Microsoft may change or remove it without notice.';
/** The explicit acknowledgement a project needs before it can use Live SharePoint List. Configuration, not proof of permission. */
export const LIST_LIVE_ACKNOWLEDGEMENT =
  'SharePoint List LiveData uses an undocumented HTML Pages runtime contract observed and validated in this tenant. Microsoft may change this behavior without notice. List records are loaded by SharePoint when the page opens. Studio does not embed list rows in the HTML file. Everyone who can view this page should also be permitted to read the source SharePoint list.';
/** Projection: component isolation and correctness, NOT a confidentiality boundary (the host delivers the readable list). */
export const LIST_PROJECTION_NOTICE =
  "SharePoint's HTML Page host may deliver additional readable list fields to the page runtime. Studio uses only the fields selected for this component.";
/** Live mode data at rest: the exported HTML never contains list rows. */
export const LIST_LIVE_AT_REST = 'List records are loaded by SharePoint when the page opens. Studio does not embed list rows in the HTML file.';
/**
 * Audit H1 (reclassified): the host delivers every readable field of every readable row into the viewer's page
 * runtime. Under the product assumption that page viewers may read the whole source list this is not a
 * confidentiality failure; it is a data-minimization concern and an audience rule for administrators.
 */
export const LIST_EXPOSURE_NOTICE =
  'Use Live SharePoint List only when everyone who can view this page is permitted to read the source list. SharePoint may deliver additional readable list fields to the page runtime even when components display only selected columns.';
export const LIST_VOLUME_NOTICE =
  'Studio has observed List LiveData only on a small test list. Microsoft may apply undocumented row, field or payload limits.';
/** Evidence, not a guarantee: Studio does not control SharePoint authorization. */
export const LIST_PERMISSION_NOTICE =
  'Permission isolation was observed once in one test tenant (a viewer who could open the page but not read the list received no list data). Studio does not control SharePoint authorization.';
export const LIST_KPI_SCOPE_NOTICE = 'Calculated from the LiveData rows currently delivered by SharePoint.';
export const LIST_FRESHNESS_HINT = 'Recent list changes may take time to appear.';
