import { ConnectorError } from '../connectors/types';
import { normalizeGuid } from '../sharepoint/url';

/**
 * THE read-only request policy for the Browser Bridge. There is exactly one copy: Studio, the companion and the
 * extension all import it (the extension bundles it). Seven operations, seven anchored GET shapes, relative paths only.
 * REGIONAL_SETTINGS and TIME_ZONE (approved 2026-11-30) are FIXED strings: nothing in them is user-controlled.
 * SITE_PAGES (v0.7, D-049) is a fixed string around one list GUID: page titles and paths for the same-site link picker.
 */
export const BRIDGE_READ_OPS = ['LISTS', 'LIST_METADATA', 'LIST_FIELDS', 'LIST_ITEMS_PREVIEW', 'REGIONAL_SETTINGS', 'TIME_ZONE', 'SITE_PAGES'] as const;
/** Site Pages library items: title, path and the folder flag (folders are dropped in the tab). Nothing about people. */
export const SITE_PAGES_SELECT = ['Title', 'FileRef', 'FSObjType'] as const;
export const MAX_SITE_PAGES = 200;
/** BaseTemplate of a Site Pages library (the only kind of list SITE_PAGES may read). */
export const SITE_PAGES_BASE_TEMPLATE = 119;
/** The only RegionalSettings properties Studio may read (site regional facts; no user, no tenant data). */
export const REGIONAL_SETTINGS_SELECT = ['LocaleId', 'DateFormat', 'DateSeparator', 'TimeSeparator', 'Time24', 'DecimalSeparator', 'ThousandSeparator', 'DigitGrouping', 'NegativeSign'] as const;
export const TIME_ZONE_SELECT = ['Id', 'Description', 'Information'] as const;
export const REGIONAL_SETTINGS_PATH = '/_api/web/RegionalSettings?$select=LocaleId,DateFormat,DateSeparator,TimeSeparator,Time24,DecimalSeparator,ThousandSeparator,DigitGrouping,NegativeSign';
export const TIME_ZONE_PATH = '/_api/web/RegionalSettings/TimeZone?$select=Id,Description,Information';
export type BridgeReadOp = (typeof BRIDGE_READ_OPS)[number];

export const MAX_URL_LENGTH = 1500;
export const MAX_EXPANDS = 8;
export const MAX_LISTS = 500;
export const MAX_FIELDS = 500;
/** Rows transferred out of the tab; one more is requested to detect truncation and discarded in the tab. */
export const MAX_PREVIEW_ROWS = 25;
export const FIELD_NAME_RE = /^[A-Za-z_][A-Za-z0-9_]{0,59}$/;
const LIST_SELECT = 'Id,Title,ItemCount,Hidden,BaseTemplate,RootFolder/ServerRelativeUrl';

const G = String.raw`guid'[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}'`;
const SEL = String.raw`[A-Za-z0-9_,/]{1,1200}`;
export const ALLOWED_BY_OP: Record<BridgeReadOp, RegExp> = {
  LISTS: new RegExp(String.raw`^/_api/web/lists\?\$select=[A-Za-z0-9_,/]{1,300}&\$expand=RootFolder&\$top=\d{1,3}$`),
  LIST_METADATA: new RegExp(String.raw`^/_api/web/lists\(${G}\)\?\$select=[A-Za-z0-9_,/]{1,300}&\$expand=RootFolder$`),
  LIST_FIELDS: new RegExp(String.raw`^/_api/web/lists\(${G}\)/fields\?\$top=\d{1,4}$`),
  LIST_ITEMS_PREVIEW: new RegExp(String.raw`^/_api/web/lists\(${G}\)/items\?\$top=\d{1,2}&\$select=${SEL}(&\$expand=[A-Za-z0-9_,]{1,300})?$`),
  REGIONAL_SETTINGS: /^\/_api\/web\/RegionalSettings\?\$select=LocaleId,DateFormat,DateSeparator,TimeSeparator,Time24,DecimalSeparator,ThousandSeparator,DigitGrouping,NegativeSign$/,
  TIME_ZONE: /^\/_api\/web\/RegionalSettings\/TimeZone\?\$select=Id,Description,Information$/,
  SITE_PAGES: new RegExp(String.raw`^/_api/web/lists\(${G}\)/items\?\$select=Title,FileRef,FSObjType&\$top=200$`),
};

export function readOpOf(url: string): BridgeReadOp | null {
  if (typeof url !== 'string' || url.length > MAX_URL_LENGTH) return null;
  return BRIDGE_READ_OPS.find((op) => ALLOWED_BY_OP[op].test(url)) ?? null;
}

export function assertReadOnlyRelativeGet(url: string): void {
  if (readOpOf(url) === null) throw new ConnectorError('invalid-input', 'The request is not an allowed read-only SharePoint GET.');
}

/** The plan path must be the shape that belongs to the declared operation (an op cannot carry another op's request). */
export function assertPlanForOp(op: string, plan: string): asserts op is BridgeReadOp {
  if (!(BRIDGE_READ_OPS as readonly string[]).includes(op) || readOpOf(plan) !== op) {
    throw new ConnectorError('invalid-input', 'The request does not match its operation.');
  }
}

/**
 * Builds the ONLY value the in-tab executor may fetch: a same-origin path (never an absolute URL, never a host)
 * made of a validated site path plus an allow-listed plan path.
 */
export function toSameOriginPath(siteServerRelativeUrl: string, plan: string): string {
  assertReadOnlyRelativeGet(plan);
  const site = siteServerRelativeUrl === '/' ? '' : siteServerRelativeUrl.replace(/\/+$/, '');
  const segments = site === '' ? [] : site.slice(1).split('/');
  const ok = (site === '' || site.startsWith('/')) && !site.startsWith('//') && segments.every((s) => s !== '' && s !== '.' && s !== '..' && /^[A-Za-z0-9%._~!$'()*+,;=:@-]+$/.test(s) && !/%2e|%2f|%5c/i.test(s));
  if (!ok) throw new ConnectorError('invalid-input', 'The site path is not valid for a same-origin request.');
  return `${site}${plan}`;
}

export interface PlanFieldLike {
  internalName: string;
  type: string;
}

export interface RestPlan {
  lists(): string;
  list(listId: string): string;
  fields(listId: string): string;
  items(listId: string, top: number, fields: PlanFieldLike[]): string;
  regionalSettings(): string;
  timeZone(): string;
  sitePages(listId: string): string;
}

function requireGuid(id: string): string {
  const g = normalizeGuid(id);
  if (!g) throw new ConnectorError('invalid-input', 'The list identifier is not a valid GUID.');
  return g;
}

export const EXPANDED_TYPES = ['person', 'multi-person', 'lookup', 'multi-lookup'];

export const restPlan: RestPlan = {
  regionalSettings: () => REGIONAL_SETTINGS_PATH,
  timeZone: () => TIME_ZONE_PATH,
  sitePages: (id) => `/_api/web/lists(guid'${requireGuid(id)}')/items?$select=${SITE_PAGES_SELECT.join(',')}&$top=${MAX_SITE_PAGES}`,
  lists: () => `/_api/web/lists?$select=${LIST_SELECT}&$expand=RootFolder&$top=${MAX_LISTS}`,
  list: (id) => `/_api/web/lists(guid'${requireGuid(id)}')?$select=${LIST_SELECT}&$expand=RootFolder`,
  fields: (id) => `/_api/web/lists(guid'${requireGuid(id)}')/fields?$top=${MAX_FIELDS}`,
  items: (id, top, fields) => {
    const t = Math.max(1, Math.min(MAX_PREVIEW_ROWS + 1, Math.floor(top)));
    const sel: string[] = [];
    const exp: string[] = [];
    for (const f of fields) {
      if (!FIELD_NAME_RE.test(f.internalName)) continue;
      if (EXPANDED_TYPES.includes(f.type) && exp.length < MAX_EXPANDS) {
        sel.push(`${f.internalName}/Title`);
        exp.push(f.internalName);
      } else if (f.type !== 'attachments' && f.type !== 'taxonomy' && !EXPANDED_TYPES.includes(f.type)) sel.push(f.internalName);
    }
    if (sel.length === 0) throw new ConnectorError('invalid-input', 'Choose at least one field for the preview, or use schema only.');
    return `/_api/web/lists(guid'${requireGuid(id)}')/items?$top=${t}&$select=${sel.join(',')}${exp.length ? `&$expand=${exp.join(',')}` : ''}`;
  },
};
