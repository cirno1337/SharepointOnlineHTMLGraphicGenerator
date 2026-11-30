import { isLiveExcelEnabled } from '../core/livedata/provider';

/**
 * Experimental SharePoint Live Excel is OFF unless the build sets VITE_EXPERIMENTAL_EXCEL_LIVE=true.
 * It relies on an undocumented SharePoint behavior observed in one tenant (see D-014).
 */
export const LIVE_ENABLED: boolean = isLiveExcelEnabled(import.meta.env as { VITE_EXPERIMENTAL_EXCEL_LIVE?: string });

import { isListLiveEnabled } from '../core/livedata/list/provider';
/** EXPERIMENTAL SharePoint List LiveData: OFF unless VITE_EXPERIMENTAL_LIST_LIVE=true (observed once in one tenant). */
export const LIST_LIVE_ENABLED: boolean = isListLiveEnabled(import.meta.env as { VITE_EXPERIMENTAL_LIST_LIVE?: string });
