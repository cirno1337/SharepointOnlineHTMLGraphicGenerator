import { useState } from 'react';
import { REGIONAL_SETTINGS_PATH, TIME_ZONE_PATH } from '../core/bridge/allowlist';
import type { RegionalProfile } from '../core/data/types';
import { describeRegionalProfile, regionalDateTimeSupported, regionalNumberSupported, regionalProfileFromSharePoint } from '../core/livedata/list/regional';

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

interface Props {
  profile: RegionalProfile | undefined;
  /** Whether the current connection can discover the settings (Browser Bridge, connected to this source). */
  canDiscover: boolean;
  busy?: boolean;
  onDiscover?: () => void;
  onChange: (p: RegionalProfile | undefined) => void;
}

/**
 * The data source's regional settings. Primary: discovered automatically through the Edge session when the schema is
 * loaded (Browser Bridge REGIONAL_SETTINGS / TIME_ZONE). Advanced/Offline fallback: paste the two SharePoint responses.
 */
export function RegionalProfileEditor({ profile, canDiscover, busy = false, onDiscover, onChange }: Props) {
  const [rs, setRs] = useState('');
  const [tz, setTz] = useState('');
  const [error, setError] = useState<string | null>(null);
  const apply = () => {
    setError(null);
    try {
      const a = responseToObject(rs);
      const b = tz.trim() ? responseToObject(tz) : undefined;
      if (!a) throw new Error('not a response');
      const p = regionalProfileFromSharePoint(a, b, new Date().toISOString(), 'sharepoint-pasted-response');
      if (!p) throw new Error('not an object');
      onChange(p);
      setRs('');
      setTz('');
    } catch {
      setError('This is not a SharePoint RegionalSettings response (JSON or the XML your browser shows).');
    }
  };
  return (
    <section aria-labelledby="regional-h" data-testid="regional-profile">
      <h4 id="regional-h">Regional settings (LiveData interpretation, experimental)</h4>
      {profile ? (
        <>
          <div role="status" aria-label="Regional profile">
            <dl className="regional-facts">
              {describeRegionalProfile(profile).map((f) => (
                <div key={f.label}>
                  <dt>{f.label}</dt>
                  <dd>{f.value}</dd>
                </div>
              ))}
            </dl>
          </div>
          <p className="muted">
            {regionalDateTimeSupported(profile) ? 'LiveData date-times in DD/MM/YYYY HH:mm are read as wall-clock times (no time zone conversion).' : 'LiveData date-times stay text with this profile (only day-month-year, 24-hour was observed).'}{' '}
            {regionalNumberSupported(profile) ? 'Grouped numbers are read with these separators.' : 'Grouped numbers stay text.'} The site time zone is metadata only: whether LiveData shows times in it has not been verified.
          </p>
        </>
      ) : (
        <p className="muted">{canDiscover ? 'Regional settings are read automatically when the schema is loaded through the Edge session.' : 'No regional settings: only invariant values (ISO dates, plain numbers, true/false) are read from LiveData.'}</p>
      )}
      {canDiscover && onDiscover && (
        <button type="button" onClick={onDiscover} disabled={busy}>
          {profile ? 'Read regional settings again' : 'Read regional settings'}
        </button>
      )}
      <details>
        <summary>Advanced / offline: set from SharePoint responses</summary>
        <p className="muted">Without an Edge session, open these read-only addresses on the site in your own browser and paste the responses. A profile discovered through the Edge session replaces a pasted one.</p>
        <p>
          <code>{REGIONAL_SETTINGS_PATH}</code>
        </p>
        <p>
          <code>{TIME_ZONE_PATH}</code>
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
        {profile && (
          <button type="button" onClick={() => onChange(undefined)}>
            Remove regional profile
          </button>
        )}
      </details>
    </section>
  );
}
