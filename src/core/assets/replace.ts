import { flattenComponents, mapComponents, type Component, type Project } from '../project';
import type { Asset } from './schema';

/**
 * Replaces one page image by another everywhere it is used (v0.7 Phase 2): `image.assetId`, `hero.assetId` (background),
 * `hero.mediaAssetId` (split layout) and `section.backgroundAssetId`. The new asset is added once (same content = same id),
 * the old one is removed. Pure: the editor dispatches it as one action, so it is one undo step.
 */
export function replaceAsset(project: Project, fromId: string, next: Asset): Project {
  const assets = project.page.assets ?? [];
  if (!assets.some((a) => a.id === fromId)) return project;
  if (next.id === fromId) {
    // same content: keep the id, take the new metadata (for example a converted label)
    return { ...project, page: { ...project.page, assets: assets.map((a) => (a.id === fromId ? next : a)) } };
  }
  const swap = (c: Component): Component => {
    switch (c.type) {
      case 'image':
        return c.assetId === fromId ? { ...c, assetId: next.id } : c;
      case 'hero': {
        if (c.assetId !== fromId && c.mediaAssetId !== fromId) return c;
        return { ...c, ...(c.assetId === fromId ? { assetId: next.id } : {}), ...(c.mediaAssetId === fromId ? { mediaAssetId: next.id } : {}) };
      }
      case 'section':
        return c.backgroundAssetId === fromId ? { ...c, backgroundAssetId: next.id } : c;
      default:
        return c;
    }
  };
  const kept = assets.filter((a) => a.id !== fromId);
  const nextAssets = kept.some((a) => a.id === next.id) ? kept : assets.flatMap((a) => (a.id === fromId ? [next] : [a]));
  return { ...project, page: { ...project.page, assets: nextAssets, components: mapComponents(project.page.components, swap) } };
}

/** Number of references to an asset (image, hero background, hero split image, section background). */
export function assetReferenceCount(project: Project, id: string): number {
  let n = 0;
  for (const c of flattenComponents(project.page.components)) {
    if (c.type === 'image' && c.assetId === id) n += 1;
    if (c.type === 'hero') n += (c.assetId === id ? 1 : 0) + (c.mediaAssetId === id ? 1 : 0);
    if (c.type === 'section' && c.backgroundAssetId === id) n += 1;
  }
  return n;
}
