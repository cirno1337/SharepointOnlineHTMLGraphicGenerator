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
  'Experimental: SharePoint List LiveData was observed in one test tenant and is not a documented API. Microsoft may change or remove it without notice.';
export const LIST_PROJECTION_NOTICE =
  "SharePoint's HTML Page host may deliver additional list fields to the page frame. Studio immediately discards fields not selected by this component.";
/**
 * Audit H1: projection limits what Studio SHOWS, not what the viewer's browser RECEIVES. The host delivers every
 * field of every row it allows the viewer to read into the page frame (visible to that viewer's browser tools).
 */
export const LIST_EXPOSURE_NOTICE =
  "Studio only shows the fields you select. SharePoint's HTML Page host still delivers every field of every row it lets the viewer read into the viewer's browser (observed: all fields, including hidden, system and person fields). Do not use List LiveData for lists whose other columns a page viewer must not be able to read.";
export const LIST_VOLUME_NOTICE =
  'Studio has observed List LiveData only on a small test list. Microsoft may apply undocumented row, field or payload limits.';
export const LIST_PERMISSION_NOTICE = 'List LiveData permission isolation has not yet been validated.';
export const LIST_KPI_SCOPE_NOTICE = 'Calculated from the LiveData rows currently delivered by SharePoint.';
export const LIST_FRESHNESS_HINT = 'Recent list changes may take time to appear.';
