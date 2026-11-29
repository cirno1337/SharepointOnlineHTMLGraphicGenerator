import { isLiveExcelEnabled } from '../core/livedata/provider';

/**
 * Experimental SharePoint Live Excel is OFF unless the build sets VITE_EXPERIMENTAL_EXCEL_LIVE=true.
 * It relies on an undocumented SharePoint behavior observed in one tenant (see D-014).
 */
export const LIVE_ENABLED: boolean = isLiveExcelEnabled(import.meta.env as { VITE_EXPERIMENTAL_EXCEL_LIVE?: string });

import { isListLiveEnabled } from '../core/livedata/list/provider';
/** EXPERIMENTAL SharePoint List LiveData: OFF unless VITE_EXPERIMENTAL_LIST_LIVE=true (observed once in one tenant). */
export const LIST_LIVE_ENABLED: boolean = isListLiveEnabled(import.meta.env as { VITE_EXPERIMENTAL_LIST_LIVE?: string });
/** Controlled tenant-test builds only: lifts the permission-isolation export gate (L2-PERM). */
export const LIST_LIVE_PERMISSION_TEST: boolean = (import.meta.env as { VITE_EXPERIMENTAL_LIST_LIVE_TENANT_TEST?: string }).VITE_EXPERIMENTAL_LIST_LIVE_TENANT_TEST === 'true';
