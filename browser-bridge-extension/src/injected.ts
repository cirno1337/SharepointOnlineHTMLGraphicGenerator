/**
 * THE injected reader. `chrome.scripting.executeScript({ func: readerMain })` serializes this function with
 * `toString()`, so it MUST be self-contained: no imports, no closure variables, no helpers outside its body
 * (`tests/bridge-injected.test.ts` runs its source in an empty sandbox to prove it).
 *
 * What it does: one same-origin GET of a path that the extension already validated against the shared allow-list
 * (`src/core/bridge/allowlist.ts`; the checks below are only defensive sanity checks, not a second policy), then
 * reduces the response inside the tab and returns a JSON string. It cannot choose a method, a URL, a header, a body or
 * any code. It reads no cookie, storage, page HTML or token, and it keeps nothing after it returns.
 */
export async function readerMain(args: { jobId: string; op: string; path: string; personFields: string[]; lookupFields: string[] }): Promise<string> {
  const MAX_RAW = 5 * 1024 * 1024;
  const MAX_OUT = 1024 * 1024;
  const MAX_CELL = 2000;
  const MAX_ROWS = 25;
  const OPS = ['LISTS', 'LIST_METADATA', 'LIST_FIELDS', 'LIST_ITEMS_PREVIEW', 'REGIONAL_SETTINGS', 'TIME_ZONE', 'SITE_PAGES'];
  const MAX_PAGES = 200;
  // Regional site facts only (approved 2026-11-30): every other property of the response stays in the tab.
  const REGIONAL_STR = ['DateSeparator', 'TimeSeparator', 'DecimalSeparator', 'ThousandSeparator', 'NegativeSign'];
  const REGIONAL_INT = ['LocaleId', 'DateFormat'];
  const BAD_KEYS = ['__proto__', 'constructor', 'prototype'];
  const FIELD_PROPS = ['Id', 'InternalName', 'Title', 'TypeAsString', 'FieldTypeKind', 'Required', 'Hidden', 'ReadOnlyField', 'Sealed', 'Indexed', 'EnforceUniqueValues', 'FromBaseType', 'MaxLength', 'LookupList', 'LookupField', 'AllowMultipleValues', 'CurrencyLocaleId', 'DisplayFormat', 'RichText', 'TermSetId', 'OutputType', 'ShowAsPercentage', 'ResultType', 'SelectionMode'];
  const SCHEMA_ATTRS = ['Decimals', 'Format', 'ResultType', 'Percentage'];

  const fail = (code: string, status?: number): string => JSON.stringify(status === undefined ? { ok: false, jobId: args.jobId, op: args.op, code } : { ok: false, jobId: args.jobId, op: args.op, code, status });
  const str = (v: unknown, max: number): string | undefined => (typeof v === 'string' ? v.slice(0, max) : undefined);
  const rec = (v: unknown): Record<string, unknown> | null => (v !== null && typeof v === 'object' && !Array.isArray(v) ? (v as Record<string, unknown>) : null);

  const path = args.path;
  if (!OPS.includes(args.op) || typeof path !== 'string' || path.length > 1500 || path.charAt(0) !== '/' || path.charAt(1) === '/' || path.indexOf('\\') >= 0 || path.indexOf('://') >= 0) return fail('network');
  for (let i = 0; i < path.length; i++) {
    const c = path.charCodeAt(i);
    if (c < 32 || c === 127) return fail('network');
  }

  let res: Response;
  try {
    res = await fetch(path, { method: 'GET', credentials: 'same-origin', redirect: 'error', cache: 'no-store', headers: { Accept: 'application/json;odata=nometadata' } });
  } catch {
    return fail('network');
  }
  if (!res.ok) return fail('http-error', res.status);
  const declared = Number(res.headers.get('content-length'));
  if (declared > MAX_RAW) return fail('response-too-large');
  let text: string;
  try {
    text = await res.text();
  } catch {
    return fail('network');
  }
  if (text.length > MAX_RAW) return fail('response-too-large');
  let json: unknown;
  try {
    json = JSON.parse(text);
  } catch {
    return fail('malformed-json');
  }
  text = '';

  const root = rec(json);
  const valueOf = (): unknown[] => (root && Array.isArray(root.value) ? (root.value as unknown[]) : []);

  const listRow = (v: unknown): Record<string, unknown> | null => {
    const r = rec(v);
    const id = r ? str(r.Id, 80) : undefined;
    const title = r ? str(r.Title, 255) : undefined;
    if (!r || id === undefined || title === undefined) return null;
    const out: Record<string, unknown> = { Id: id, Title: title };
    if (typeof r.ItemCount === 'number' && Number.isInteger(r.ItemCount)) out.ItemCount = r.ItemCount;
    if (typeof r.Hidden === 'boolean') out.Hidden = r.Hidden;
    if (typeof r.BaseTemplate === 'number' && Number.isInteger(r.BaseTemplate)) out.BaseTemplate = r.BaseTemplate;
    const rf = rec(r.RootFolder);
    const sru = rf ? str(rf.ServerRelativeUrl, 500) : undefined;
    if (sru !== undefined) out.RootFolder = { ServerRelativeUrl: sru };
    return out;
  };

  const fieldRow = (v: unknown): Record<string, unknown> | null => {
    const r = rec(v);
    if (!r || str(r.InternalName, 255) === undefined) return null;
    const out: Record<string, unknown> = {};
    for (const k of FIELD_PROPS) {
      const x = r[k];
      if (typeof x === 'string') out[k] = x.slice(0, 255);
      else if ((typeof x === 'number' && Number.isFinite(x)) || typeof x === 'boolean') out[k] = x;
    }
    if (Array.isArray(r.Choices)) out.Choices = (r.Choices as unknown[]).filter((c): c is string => typeof c === 'string').slice(0, 200).map((c) => c.slice(0, 255));
    // Only a few formatting attributes are extracted from the schema XML; column-formatting JSON is never read.
    const xml = typeof r.SchemaXml === 'string' ? r.SchemaXml.slice(0, 20000) : '';
    const tag = /^<Field\s[^>]*>/.exec(xml);
    if (tag) {
      const parts: string[] = [];
      for (const a of SCHEMA_ATTRS) {
        const m = new RegExp('\\b' + a + '="([A-Za-z0-9_.-]{1,40})"').exec(tag[0]);
        if (m) parts.push(a + '="' + m[1] + '"');
      }
      if (parts.length) out.SchemaXml = '<Field ' + parts.join(' ') + '/>';
    }
    return out;
  };

  const requested = (): string[] => {
    const m = /[?&]\$select=([A-Za-z0-9_,/]+)/.exec(path);
    return m && m[1] ? m[1].split(',').map((s) => s.split('/')[0] as string) : [];
  };

  const cell = (key: string, v: unknown): unknown => {
    const one = (x: unknown): unknown => {
      if (typeof x === 'string') return x.slice(0, MAX_CELL);
      if (typeof x === 'number') return Number.isFinite(x) ? x : null;
      if (typeof x === 'boolean') return x;
      const o = rec(x);
      if (!o) return null;
      if (args.personFields.indexOf(key) >= 0) {
        const t = str(o.Title, 255);
        return t === undefined ? null : { Title: t };
      }
      if (args.lookupFields.indexOf(key) >= 0) {
        const t = str(o.Title, 255) ?? str(o.LookupValue, 255);
        return t === undefined ? null : { displayValue: t, hasId: o.Id !== undefined && o.Id !== null };
      }
      return null;
    };
    if (Array.isArray(v)) return (v as unknown[]).slice(0, 50).map(one).filter((x) => x !== null);
    return v === undefined || v === null ? null : one(v);
  };

  const regional = (v: unknown): Record<string, unknown> => {
    const r = rec(v) ?? {};
    const out: Record<string, unknown> = {};
    for (const k of REGIONAL_INT) {
      const x = r[k];
      if (typeof x === 'number' && Number.isInteger(x) && x >= 0 && x <= 100000) out[k] = x;
    }
    for (const k of REGIONAL_STR) {
      const x = r[k];
      if (typeof x === 'string' && x.length >= 1 && x.length <= 3) out[k] = x;
    }
    if (typeof r.Time24 === 'boolean') out.Time24 = r.Time24;
    if (typeof r.DigitGrouping === 'string' && r.DigitGrouping.length <= 20) out.DigitGrouping = r.DigitGrouping;
    return out;
  };
  const timeZone = (v: unknown): Record<string, unknown> => {
    const r = rec(v) ?? {};
    const out: Record<string, unknown> = {};
    if (typeof r.Id === 'number' && Number.isInteger(r.Id) && r.Id >= -1 && r.Id <= 100000) out.Id = r.Id;
    if (typeof r.Description === 'string') out.Description = r.Description.slice(0, 120);
    const info = rec(r.Information);
    if (info) {
      const i: Record<string, unknown> = {};
      for (const k of ['Bias', 'StandardBias', 'DaylightBias']) {
        const x = info[k];
        if (typeof x === 'number' && Number.isInteger(x) && x >= -1440 && x <= 1440) i[k] = x;
      }
      out.Information = i;
    }
    return out;
  };

  // SITE_PAGES (D-049): files only (FSObjType 0), server-relative .aspx or .html paths without traversal, and their titles.
  // Every other property (Author, Editor, ids, dates...) stays in the tab.
  const sitePage = (v: unknown): Record<string, unknown> | null => {
    const r = rec(v);
    if (!r || (r.FSObjType !== 0 && r.FSObjType !== '0')) return null;
    const ref = r.FileRef;
    if (typeof ref !== 'string' || ref.length > 400 || ref.charAt(0) !== '/' || ref.indexOf('//') >= 0 || ref.indexOf('\\') >= 0 || ref.indexOf('?') >= 0 || ref.indexOf('#') >= 0 || !/\.(?:aspx|html)$/i.test(ref) || /%2e%2e|%2f|%5c/i.test(ref)) return null;
    for (let i = 0; i < ref.length; i++) {
      const c = ref.charCodeAt(i);
      if (c < 32 || c === 127) return null;
    }
    const segs = ref.split('/');
    for (let i = 1; i < segs.length; i++) if (segs[i] === '' || segs[i] === '.' || segs[i] === '..') return null;
    const out: Record<string, unknown> = { FileRef: ref };
    if (typeof r.Title === 'string' && r.Title !== '') out.Title = r.Title.slice(0, 255);
    return out;
  };

  let data: unknown;
  if (args.op === 'SITE_PAGES') data = { value: valueOf().slice(0, MAX_PAGES).map(sitePage).filter((x) => x !== null) };
  else if (args.op === 'REGIONAL_SETTINGS') data = regional(json);
  else if (args.op === 'TIME_ZONE') data = timeZone(json);
  else if (args.op === 'LISTS') data = { value: valueOf().slice(0, 500).map(listRow).filter((x) => x !== null) };
  else if (args.op === 'LIST_METADATA') {
    data = listRow(json);
    if (data === null) return fail('malformed-json');
  } else if (args.op === 'LIST_FIELDS') data = { value: valueOf().slice(0, 500).map(fieldRow).filter((x) => x !== null) };
  else {
    const wanted = requested();
    const all = valueOf();
    const rows: unknown[] = [];
    for (const raw of all.slice(0, MAX_ROWS)) {
      const r = rec(raw);
      if (!r) continue;
      const out: Record<string, unknown> = {};
      for (const k of Object.keys(r)) {
        if (BAD_KEYS.indexOf(k) >= 0) continue;
        if (k === 'Id' || k === 'ID' || wanted.indexOf(k) >= 0) out[k] = cell(k, r[k]);
      }
      rows.push(out);
    }
    // The extra row used to detect truncation is dropped here, inside the tab, and never transferred.
    data = { value: rows, truncated: all.length > MAX_ROWS };
  }
  const result = JSON.stringify({ ok: true, jobId: args.jobId, op: args.op, status: res.status, data });
  return result.length > MAX_OUT ? fail('response-too-large') : result;
}
