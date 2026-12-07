import { isSitePageRef } from '../bridge/minimized';
import { SITE_PAGES_BASE_TEMPLATE } from '../bridge/allowlist';
import type { SharePointListSummary, SitePageRef } from '../connectors/types';
import { isSafeHref } from '../project';

/**
 * v0.7 Phase 3 (D-049): same-site link suggestions for the editor's link fields. Built from the LISTS result (document
 * and page libraries) and SITE_PAGES (pages). Memory only: never stored in the project, never exported. Each href is a
 * root-relative, percent-encoded path that passes the same `isSafeHref` rule as a typed value.
 */
export interface SiteLink {
  kind: 'page' | 'library';
  label: string;
  href: string;
}

/**
 * Document Library only. Site Pages (119) is not suggested as a library: its pages are listed by SITE_PAGES.
 * A library link opens its default view: from inside the SharePoint HTML page viewer, a library ROOT folder URL opened
 * the site home (`?web=1`) instead of the library (V07-T03, 2026-12-07).
 */
export const LINKABLE_LIBRARY_TEMPLATES = [101] as const;
export const LIBRARY_VIEW_SUFFIX = '/Forms/AllItems.aspx';
export const MAX_SITE_LINKS = 400;

function encodePath(path: string): string | null {
  try {
    const href = path
      .split('/')
      .map((s) => encodeURIComponent(decodeURIComponent(s)))
      .join('/');
    return isSafeHref(href) && href.startsWith('/') && !href.startsWith('//') ? href : null;
  } catch {
    return null;
  }
}

/** Libraries a link can point to: visible document libraries of the site. */
export function linkableLibraries(lists: readonly SharePointListSummary[]): SharePointListSummary[] {
  return lists.filter((l) => !l.hidden && l.baseTemplate !== undefined && (LINKABLE_LIBRARY_TEMPLATES as readonly number[]).includes(l.baseTemplate) && !!l.serverRelativeUrl);
}

/** Site Pages libraries whose pages SITE_PAGES may read. */
export function sitePagesLibraries(lists: readonly SharePointListSummary[]): SharePointListSummary[] {
  return lists.filter((l) => !l.hidden && l.baseTemplate === SITE_PAGES_BASE_TEMPLATE);
}

export function buildSiteLinks(lists: readonly SharePointListSummary[], pages: readonly SitePageRef[]): SiteLink[] {
  const out: SiteLink[] = [];
  const seen = new Set<string>();
  const add = (kind: SiteLink['kind'], label: string, path: string) => {
    const href = encodePath(path);
    if (!href || seen.has(href.toLowerCase()) || out.length >= MAX_SITE_LINKS) return;
    seen.add(href.toLowerCase());
    out.push({ kind, label: label.replace(/\s+/g, ' ').trim().slice(0, 255) || href, href });
  };
  // first occurrence of a path wins; then pages are listed by title
  const unique = [...new Map(pages.filter((p) => isSitePageRef(p.fileRef)).reverse().map((p) => [p.fileRef.toLowerCase(), p])).values()];
  for (const p of unique.sort((a, b) => (a.title ?? a.fileRef).localeCompare(b.title ?? b.fileRef))) add('page', p.title ?? p.fileRef.split('/').pop() ?? p.fileRef, p.fileRef);
  for (const l of [...linkableLibraries(lists)].sort((a, b) => a.title.localeCompare(b.title))) add('library', l.title, `${(l.serverRelativeUrl as string).replace(/\/+$/, '')}${LIBRARY_VIEW_SUFFIX}`);
  return out;
}
