import type { SiteLink } from '../core/sharepoint/siteLinks';

/** The one <datalist> every link field points to (v0.7, D-049). Empty until "Find page links on this site" runs. */
export const SITE_LINKS_LIST_ID = 'sphs-site-links';

export function SiteLinkList({ links }: { links: readonly SiteLink[] }) {
  return (
    <datalist id={SITE_LINKS_LIST_ID} data-testid="site-links">
      {links.map((l) => (
        <option key={l.href} value={l.href} label={`${l.kind === 'page' ? 'Page' : 'Library'}: ${l.label}`} />
      ))}
    </datalist>
  );
}
