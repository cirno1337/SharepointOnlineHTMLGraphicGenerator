/** List LiveData component states (shared by the runtime, the editor's mock preview and the tests). */
export type ListLiveState =
  | 'LIVE'
  | 'LOADING'
  | 'EDIT_MODE_UNAVAILABLE'
  | 'HOST_ACCESS_DENIED'
  | 'HOST_ERROR'
  | 'NO_PREFETCH'
  | 'NOT_DELIVERED'
  | 'NO_ROWS_DELIVERED'
  | 'UNSUPPORTED_FORMAT'
  | 'MALFORMED_DATA'
  | 'FIELD_MISSING'
  | 'TYPE_WARNING'
  | 'PAYLOAD_TOO_LARGE'
  | 'SNAPSHOT_FALLBACK'
  | 'ERROR_WITHOUT_FALLBACK';

/**
 * Messages for normal viewers: no raw payload, host message, identifier or field value ever appears. A missing
 * prefetch is shown with the editor message because SharePoint edit mode delivers no LiveData (L1-EDIT); the runtime
 * does not rely on URL detection to tell the two apart.
 */
const MESSAGES: Record<ListLiveState, string> = {
  LIVE: '',
  LOADING: 'Loading live data…',
  EDIT_MODE_UNAVAILABLE: 'Live data is unavailable in the SharePoint editor. Publish or preview the page to load current data.',
  NO_PREFETCH: 'Live data is unavailable in the SharePoint editor or was not delivered. Publish or preview the page to load current data.',
  HOST_ACCESS_DENIED: 'SharePoint did not deliver this list to you. You may not have access to the list.',
  HOST_ERROR: 'SharePoint could not deliver this list right now. Try Refresh later.',
  // L2-PERM Case C (TENANT_OBSERVED_ONCE): a viewer without list access received a "rows" result without readable content and without an error
  NOT_DELIVERED: 'SharePoint did not deliver readable list data. You may not have access to the list, or the data is unavailable.',
  NO_ROWS_DELIVERED: 'SharePoint delivered no list rows. The list may be empty, or you may not have access to it.',
  UNSUPPORTED_FORMAT: 'SharePoint delivered this list in a format Studio does not recognize.',
  MALFORMED_DATA: 'The list data SharePoint delivered could not be read.',
  FIELD_MISSING: 'A column this component uses is no longer delivered by the list.',
  TYPE_WARNING: '',
  PAYLOAD_TOO_LARGE: 'This list is too large for Studio to show safely.',
  SNAPSHOT_FALLBACK: '',
  ERROR_WITHOUT_FALLBACK: 'Live data is unavailable.',
};

export function listStateMessage(s: ListLiveState): string {
  return MESSAGES[s];
}
