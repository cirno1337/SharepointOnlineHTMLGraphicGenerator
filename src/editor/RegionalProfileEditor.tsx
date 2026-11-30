import { useState } from 'react';
import type { RegionalProfile } from '../core/data/types';
import { regionalProfileFromSharePoint, regionalDateTimeSupported, regionalNumberSupported } from '../core/livedata/list/regional';

/** The read-only GET shapes the author can open in their own signed-in browser (Studio does not call them). */
export const REGIONAL_SETTINGS_GET = '/_api/web/RegionalSettings?$select=LocaleId,DateFormat,DateSeparator,TimeSeparator,Time24,DecimalSeparator,ThousandSeparator,DigitGrouping,NegativeSign';
export const REGIONAL_TIMEZONE_GET = '/_api/web/RegionalSettings/TimeZone?$select=Id,Description,Information';

/** A short, value-free description of a profile. */
export function describeProfile(p: RegionalProfile): string[] {
  const out: string[] = [];
  out.push(`Locale ${p.localeId ?? 'unknown'}; date order ${p.dateOrder === 'unknown' ? 'unknown' : p.dateOrder.toUpperCase()}${p.dateSeparator ? `, separator "${p.dateSeparator}"` : ''}; ${p.time24 === true ? '24-hour' : p.time24 === false ? '12-hour' : 'clock unknown'} time.`);
  out.push(`Numbers: decimal "${p.decimalSeparator ?? '?'}", thousands "${p.thousandSeparator ?? '?'}".`);
  out.push(`Date-times: ${regionalDateTimeSupported(p) ? 'regional parsing enabled (DD/MM/YYYY HH:mm)' : 'regional form not supported (only day-month-year, 24-hour was observed); values stay text'}.`);
  out.push(`Numbers: ${regionalNumberSupported(p) ? 'regional parsing enabled' : 'separators not usable; values stay text unless plain digits'}.`);
  out.push(p.booleanLabels ? 'Yes/No: observed mapping ("Yes" true, "No" false).' : 'Yes/No: no observed mapping; words stay text.');
  if (p.timeZone) out.push(`Time zone (metadata only, not used for conversion): ${p.timeZone.description ?? `id ${p.timeZone.id ?? '?'}`}.`);
  return out;
}

/**
 * A SharePoint REST response as a plain object: JSON (nometadata, minimal or verbose `{"d": …}`) or the Atom XML a
 * browser shows for an `_api` address (`m:properties` with `d:` children, typed by `m:type`). Nested objects (the time
 * zone's Information) are read one level deep. Nothing else is kept.
 */
export function responseToObject(text: string, parser: Pick<DOMParser, 'parseFromString'> | undefined = typeof DOMParser === 'undefined' ? undefined : new DOMParser()): Record<string, unknown> | null {
  const t = text.trim();
  if (t.startsWith('{')) {
    const j = JSON.parse(t) as Record<string, unknown>;
    const d = j.d && typeof j.d === 'object' ? (j.d as Record<string, unknown>) : j;
    return d;
  }
  if (!t.startsWith('<') || !parser) return null;
  const doc = parser.parseFromString(t, 'application/xml');
  if (doc.getElementsByTagName('parsererror').length) return null;
  const props = doc.getElementsByTagNameNS('http://schemas.microsoft.com/ado/2007/08/dataservices/metadata', 'properties')[0];
  if (!props) return null;
  const read = (el: Element): unknown => {
    const type = el.getAttributeNS('http://schemas.microsoft.com/ado/2007/08/dataservices/metadata', 'type') ?? '';
    const kids = Array.from(el.children);
    if (kids.length) return Object.fromEntries(kids.map((k) => [k.localName, read(k)]));
    const v = el.textContent ?? '';
    if (/^Edm\.(Int16|Int32|Int64|Byte)$/.test(type)) return Number.isInteger(Number(v)) ? Number(v) : v;
    if (type === 'Edm.Boolean') return v === 'true';
    return v;
  };
  return Object.fromEntries(Array.from(props.children).map((k) => [k.localName, read(k)]));
}

/**
 * EXPERIMENTAL regional interpretation profile of a List LiveData source. The author pastes the JSON of the two GETs
 * above (opened in their own browser); only known regional properties are kept, never user identity or values.
 */
export function RegionalProfileEditor({ profile, onChange }: { profile: RegionalProfile | undefined; onChange: (p: RegionalProfile | undefined) => void }) {
  const [rs, setRs] = useState('');
  const [tz, setTz] = useState('');
  const [error, setError] = useState<string | null>(null);
  const apply = () => {
    setError(null);
    try {
      const a = responseToObject(rs);
      const b = tz.trim() ? responseToObject(tz) : undefined;
      if (!a) throw new Error('not a response');
      const p = regionalProfileFromSharePoint(a, b, new Date().toISOString());
      if (!p) throw new Error('not an object');
      onChange(p);
      setRs('');
      setTz('');
    } catch {
      setError('This is not a SharePoint RegionalSettings response (JSON or the XML your browser shows).');
    }
  };
  return (
    <fieldset data-testid="regional-profile">
      <legend>LiveData interpretation (experimental)</legend>
      <p className="muted">SharePoint delivered dates, numbers and Yes/No as site-formatted text in the one test tenant observed (DD/MM/YYYY HH:mm, "9,999", "Yes"). With the site's regional settings, Studio reads those forms; without them, such values stay text. Whether LiveData follows the site settings or the viewer's preferences is not verified.</p>
      {profile ? (
        <>
          <ul role="status" aria-label="Regional profile">
            {describeProfile(profile).map((l) => (
              <li key={l}>{l}</li>
            ))}
          </ul>
          <button type="button" onClick={() => onChange(undefined)}>
            Remove regional profile
          </button>
        </>
      ) : (
        <p className="muted">No regional profile: only invariant values (ISO dates, plain numbers, true/false) are read.</p>
      )}
      <details>
        <summary>Set from SharePoint regional settings</summary>
        <p className="muted">
          Open these read-only addresses on the site in your own browser and paste the responses (Studio does not call them; the Browser Bridge allow-list does not include them):
        </p>
        <p>
          <code>{REGIONAL_SETTINGS_GET}</code>
        </p>
        <p>
          <code>{REGIONAL_TIMEZONE_GET}</code>
        </p>
        <label className="field">
          RegionalSettings response (JSON or XML)
          <textarea aria-label="RegionalSettings response" rows={4} value={rs} spellCheck={false} onChange={(e) => setRs(e.target.value)} />
        </label>
        <label className="field">
          TimeZone response (JSON or XML, optional)
          <textarea aria-label="TimeZone response" rows={3} value={tz} spellCheck={false} onChange={(e) => setTz(e.target.value)} />
        </label>
        <button type="button" onClick={apply} disabled={!rs.trim()}>
          Use these regional settings
        </button>
        {error && <p role="alert">{error}</p>}
      </details>
    </fieldset>
  );
}
