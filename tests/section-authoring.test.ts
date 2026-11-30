import { describe, expect, it } from 'vitest';
import { exportContext, renderPage } from '../src/core/export/render';
import { emptyProject, flattenComponents, newComponent, parseProject, projectAtRest, type Component } from '../src/core/project';
import { historyReducer, initHistory, reducer } from '../src/editor/state';

function withSection() {
  const base = emptyProject();
  const sec = newComponent('section');
  if (sec.type !== 'section') throw new Error('expected section');
  const project = { ...base, page: { ...base.page, components: [...base.page.components, sec] } };
  return { project, secId: sec.id };
}

describe('UX-P0-02 Section container authoring', () => {
  it('adds components inside a section and blocks nested sections', () => {
    const { project, secId } = withSection();
    const afterKpi = reducer(project, { type: 'add', component: 'kpi', sectionId: secId });
    const sec = afterKpi.page.components.find((c) => c.id === secId);
    expect(sec?.type).toBe('section');
    if (sec?.type === 'section') {
      expect(sec.children).toHaveLength(1);
      expect(sec.children[0]?.type).toBe('kpi');
    }

    // Attempt to add a section inside a section stays top-level (1-level rule)
    const afterNested = reducer(afterKpi, { type: 'add', component: 'section', sectionId: secId });
    const parent = afterNested.page.components.find((c) => c.id === secId);
    if (parent?.type === 'section') {
      expect(parent.children).toHaveLength(1);
    }
    expect(afterNested.page.components.filter((c) => c.type === 'section')).toHaveLength(2);
  });

  it('moves existing top-level leaf into section, reorders children, and moves child out of section', () => {
    const { project, secId } = withSection();
    const h1Id = project.page.components[0]!.id;
    const withMovedIn = reducer(project, { type: 'move-into-section', id: h1Id, sectionId: secId });
    expect(withMovedIn.page.components).toHaveLength(1);
    const withSecond = reducer(withMovedIn, { type: 'add', component: 'text', sectionId: secId });
    const sec1 = withSecond.page.components[0];
    expect(sec1?.type === 'section' ? sec1.children.map((c) => c.type) : []).toEqual(['heading', 'text']);

    // Reorder inside section
    const textId = sec1?.type === 'section' ? sec1.children[1]!.id : '';
    const reordered = reducer(withSecond, { type: 'move', id: textId, dir: -1 });
    const sec2 = reordered.page.components[0];
    expect(sec2?.type === 'section' ? sec2.children.map((c) => c.type) : []).toEqual(['text', 'heading']);

    // Attempting to move a section into another section is ignored
    const twoSections = reducer(reordered, { type: 'add', component: 'section' });
    const secBId = twoSections.page.components[1]!.id;
    const blockedNest = reducer(twoSections, { type: 'move-into-section', id: secBId, sectionId: secId });
    expect(blockedNest).toBe(twoSections);

    // Move child back out to page root
    const movedOut = reducer(reordered, { type: 'move-out-of-section', id: textId });
    expect(movedOut.page.components).toHaveLength(2);
    expect(movedOut.page.components[1]?.id).toBe(textId);
    expect((movedOut.page.components[0] as Extract<Component, { type: 'section' }>).children).toHaveLength(1);
  });

  it('duplicates child cleanly and deep-copies a populated section with fresh IDs', () => {
    const { project, secId } = withSection();
    const withChild = reducer(project, { type: 'add', component: 'kpi', sectionId: secId });
    const sec = withChild.page.components.find((c) => c.id === secId) as Extract<Component, { type: 'section' }>;
    const childId = sec.children[0]!.id;

    // Duplicate child inside section
    const dupChild = reducer(withChild, { type: 'duplicate', id: childId });
    const secAfterChildDup = dupChild.page.components.find((c) => c.id === secId) as Extract<Component, { type: 'section' }>;
    expect(secAfterChildDup.children).toHaveLength(2);
    expect(secAfterChildDup.children[0]!.id).not.toBe(secAfterChildDup.children[1]!.id);

    // Duplicate section deep-copies children with fresh IDs
    const dupSec = reducer(dupChild, { type: 'duplicate', id: secId });
    const sections = dupSec.page.components.filter((c): c is Extract<Component, { type: 'section' }> => c.type === 'section');
    expect(sections).toHaveLength(2);
    expect(sections[0]!.id).not.toBe(sections[1]!.id);
    expect(sections[1]!.children).toHaveLength(2);
    const origIds = new Set(sections[0]!.children.map((c) => c.id));
    for (const copyChild of sections[1]!.children) {
      expect(origIds.has(copyChild.id)).toBe(false);
    }
  });

  it('supports section delete (removes section+children), unwrap-section, and undo/redo', () => {
    const { project, secId } = withSection();
    let hist = initHistory(project);
    hist = historyReducer(hist, { type: 'add', component: 'callout', sectionId: secId });
    const sec = hist.present.page.components.find((c) => c.id === secId) as Extract<Component, { type: 'section' }>;
    const calloutId = sec.children[0]!.id;

    // Unwrap preserves child at top level; undo restores section wrapper
    hist = historyReducer(hist, { type: 'unwrap-section', id: secId });
    expect(hist.present.page.components.some((c) => c.id === secId)).toBe(false);
    expect(hist.present.page.components.some((c) => c.id === calloutId)).toBe(true);

    hist = historyReducer(hist, { type: 'undo' });
    expect(hist.present.page.components.some((c) => c.id === secId)).toBe(true);

    // Delete section removes section + children; undo restores both
    hist = historyReducer(hist, { type: 'remove', id: secId });
    expect(flattenComponents(hist.present.page.components).some((c) => c.id === calloutId)).toBe(false);

    hist = historyReducer(hist, { type: 'undo' });
    expect(flattenComponents(hist.present.page.components).some((c) => c.id === calloutId)).toBe(true);

    hist = historyReducer(hist, { type: 'redo' });
    expect(flattenComponents(hist.present.page.components).some((c) => c.id === calloutId)).toBe(false);
  });

  it('rejects recursive section nesting on parseProject and strips at-rest live snapshots inside section children', () => {
    const { project, secId } = withSection();
    const nestedRaw = structuredClone(project);
    const sec = nestedRaw.page.components.find((c) => c.id === secId) as { children: unknown[] };
    sec.children.push({ id: 'bad-sec', type: 'section', title: '', layout: 'stack', gap: 'normal', maxWidth: 'full', align: 'start', background: 'none', border: 'none', padding: 'none', children: [] });
    expect(parseProject(nestedRaw).ok).toBe(false);

    // ZERO_DATA_AT_REST inside section children
    const withLiveChild = structuredClone(project);
    const parent = withLiveChild.page.components.find((c) => c.id === secId) as Extract<Component, { type: 'section' }>;
    parent.children.push({
      id: 'dt1',
      type: 'dataTable',
      caption: 'Tickets',
      showHeader: true,
      density: 'comfortable',
      striped: false,
      maxRows: 10,
      emptyText: 'None',
      binding: {
        dataSourceId: 'ds1',
        fields: ['Title'],
        mode: 'live',
        snapshot: { fields: ['Title'], rows: [{ id: 'r1', values: { Title: 'Secret row' } }], partial: false, takenAt: '2026-01-01T00:00:00Z', confirmedAt: '2026-01-01T00:00:00Z', filtersKey: '' },
        filters: [],
        sorts: [],
      },
    });
    const cleaned = projectAtRest(withLiveChild);
    const flat = flattenComponents(cleaned.page.components).find((c) => c.id === 'dt1');
    expect(flat?.type === 'dataTable' ? flat.binding.snapshot : 'missing').toBeUndefined();
  });

  it('renders Empty section affordance only in editor target and excludes it from exported HTML', () => {
    const { project } = withSection();
    const editorHtml = renderPage(project, undefined, { target: 'editor', previews: {}, connected: [] });
    expect(editorHtml).toContain('Empty section');
    expect(editorHtml).toContain('sphs-section-empty');
    expect(editorHtml).toContain('Add component');

    const exportedHtml = renderPage(project, exportContext());
    expect(exportedHtml).not.toContain('Empty section');
    expect(exportedHtml).not.toContain('sphs-section-empty');
    expect(exportedHtml).not.toContain('data-sphs-editor-only');
  });
});
