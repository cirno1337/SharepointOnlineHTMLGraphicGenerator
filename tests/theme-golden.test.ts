import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { renderPage } from '../src/core/export/render';
import { parseProject } from '../src/core/project';

/**
 * D-039 contract: projects saved before v0.6 (no `theme`) render exactly as v0.5 did. The fixtures and the expected
 * HTML were captured from commit 1aaaf7e (v0.5 TECHNICAL_PREVIEW_VALIDATED_ONCE) and must never be regenerated.
 * The single intentional, owner-approved edit: D-051 removed the Content-Security-Policy <meta> line from every
 * golden file (nothing else changed); a Studio meta CSP blocked SharePoint link handling (V07-T03).
 */
const PROJECTS = 'tests/fixtures/projects';
const GOLDEN = 'tests/fixtures/golden-v05';
const ctx = { exportedAt: '2026-12-04T09:00:00.000Z', studioBuild: '0.5.0+golden' };
const editor = { target: 'editor' as const, previews: {}, connected: [] };
const names = readdirSync(PROJECTS).filter((n) => n.endsWith('.json')).map((n) => n.replace(/\.json$/, ''));
const golden = (p: string) => readFileSync(join(GOLDEN, p), 'utf8').replace(/\r\n/g, '\n');

describe('classic theme is byte-identical to v0.5 (legacy projects)', () => {
  it('has the frozen fixtures (v0.1 minimal, v0.3 legacy Live KPI, v0.4 sections, every v0.5 template)', () => {
    expect(names).toEqual(expect.arrayContaining(['v01-minimal', 'v03-legacy-livekpi', 'v04-sections', 'v05-template-technical-preview-demo', 'v05-template-compatibility-baseline']));
    expect(names.length).toBeGreaterThanOrEqual(10);
  });

  it.each(names)('%s loads, has no theme, and exports and previews byte-identically', (name) => {
    const r = parseProject(JSON.parse(readFileSync(join(PROJECTS, `${name}.json`), 'utf8')));
    expect(r.ok).toBe(true);
    if (!r.ok) return;
    expect(r.project.page.theme).toBeUndefined();
    expect(renderPage(r.project, ctx, undefined, { listLive: true })).toBe(golden(`${name}.export.html`));
    expect(renderPage(r.project, undefined, editor)).toBe(golden(`${name}.editor.html`));
  });

  it.each(names)('%s with an explicit { preset: "classic" } is also byte-identical', (name) => {
    const r = parseProject(JSON.parse(readFileSync(join(PROJECTS, `${name}.json`), 'utf8')));
    if (!r.ok) throw new Error(r.error);
    const p = { ...r.project, page: { ...r.project.page, theme: { preset: 'classic' as const } } };
    expect(renderPage(p, ctx, undefined, { listLive: true })).toBe(golden(`${name}.export.html`));
  });
});
