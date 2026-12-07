import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join } from 'node:path';
import { describe, expect, it } from 'vitest';
import { EDITOR_SELECT_CSS, exportContext, renderPage, withEditorId } from '../src/core/export/render';
import { flattenComponents, newComponent, type Component } from '../src/core/project';
import { buildTemplateProject, TEMPLATE_CATALOG } from '../src/core/templates/catalog';
import { highlightMessage, injectEditorHead, selectedIdFromMessage, selectionScript } from '../src/editor/previewSelection';
import { COALESCE_MS, historyReducer, initHistory, isDirty, textEditKey } from '../src/editor/state';
import { emptyProject } from '../src/core/project';

const editor = { target: 'editor' as const, previews: {}, connected: [] };
const NONCE = '0123456789abcdef0123456789abcdef';

describe('v0.7 click-to-select: editor ids (D-047)', () => {
  it('adds the attribute to the first start tag only', () => {
    expect(withEditorId('<p>a</p><p>b</p>', 'c1')).toBe('<p data-sphs-editor-id="c1">a</p><p>b</p>');
    expect(withEditorId('<section class="x">', 'c1')).toBe('<section data-sphs-editor-id="c1" class="x">');
    expect(withEditorId('', 'c1')).toBe('');
    expect(withEditorId('text <p>', 'c1')).toBe('text <p>');
    expect(withEditorId('<p>', 'a"b')).toBe('<p>');
    expect(withEditorId('<p>', 'x'.repeat(65))).toBe('<p>');
  });

  it.each(TEMPLATE_CATALOG.map((t) => t.id))('template %s: every rendered component is selectable in the editor and never in the export', (id) => {
    const p = buildTemplateProject(id);
    const editorHtml = renderPage(p, undefined, editor, { editorSelect: true });
    for (const c of flattenComponents(p.page.components)) {
      const n = editorHtml.split(`data-sphs-editor-id="${c.id}"`).length - 1;
      expect(n, `${c.type} ${c.id}`).toBeLessThanOrEqual(1);
      if (c.type !== 'image') expect(n, `${c.type} ${c.id}`).toBe(1);
    }
    expect(editorHtml).toContain(EDITOR_SELECT_CSS);
    // exports: default, with the flag (ignored outside the editor target), and the listLive build
    for (const html of [renderPage(p, exportContext()), renderPage(p, exportContext(), undefined, { editorSelect: true }), renderPage(p, exportContext(), undefined, { listLive: true, editorSelect: true })]) {
      expect(html).not.toContain('data-sphs-editor');
      expect(html).not.toContain('[data-sphs-editor-id]');
    }
    // the editor preview without the flag is unchanged (frozen goldens rely on it)
    expect(renderPage(p, undefined, editor)).not.toContain('data-sphs-editor-id');
  });

  it('section children are selectable separately from their section', () => {
    const p = emptyProject();
    const sec = newComponent('section') as Extract<Component, { type: 'section' }>;
    const kid = newComponent('text');
    p.page.components = [{ ...sec, children: [kid as Extract<Component, { type: 'text' }>] }];
    const html = renderPage(p, undefined, editor, { editorSelect: true });
    expect(html).toContain(`data-sphs-editor-id="${sec.id}"`);
    expect(html).toContain(`<p data-sphs-editor-id="${kid.id}">`);
  });
});

describe('v0.7 click-to-select: preview script and messages', () => {
  it('script is self-contained: no network, no storage, no cookies; refuses a bad nonce', () => {
    const s = selectionScript(NONCE);
    expect(s).toContain(NONCE);
    for (const bad of ['fetch', 'XMLHttpRequest', 'WebSocket', 'localStorage', 'sessionStorage', 'indexedDB', 'cookie', 'eval(', 'innerHTML']) expect(s).not.toContain(bad);
    expect(s).toContain("'input,select,textarea,button,label'");
    expect(selectionScript('not-a-nonce')).toBe('');
  });

  it('injects editor parts before the meta CSP', () => {
    const html = '<!doctype html><html><head>\n<meta http-equiv="Content-Security-Policy" content="x"></head></html>';
    const out = injectEditorHead(html, [selectionScript(NONCE)]);
    expect(out.indexOf('<script')).toBeLessThan(out.indexOf('Content-Security-Policy'));
    expect(injectEditorHead(html, [''])).toBe(html);
  });

  it('accepts only messages from the frame, with the nonce, for a known id', () => {
    const frame = {} as Window;
    const known = new Set(['c1']);
    const ok = { source: frame, data: { kind: 'sphs-select', nonce: NONCE, id: 'c1' } };
    expect(selectedIdFromMessage(ok, frame, NONCE, known)).toBe('c1');
    expect(selectedIdFromMessage({ ...ok, source: {} as Window }, frame, NONCE, known)).toBeNull();
    expect(selectedIdFromMessage({ ...ok, data: { ...ok.data, nonce: 'f'.repeat(32) } }, frame, NONCE, known)).toBeNull();
    expect(selectedIdFromMessage({ ...ok, data: { ...ok.data, id: 'c2' } }, frame, NONCE, known)).toBeNull();
    expect(selectedIdFromMessage({ ...ok, data: { ...ok.data, kind: 'other' } }, frame, NONCE, known)).toBeNull();
    expect(selectedIdFromMessage({ ...ok, data: 'c1' }, frame, NONCE, known)).toBeNull();
    expect(selectedIdFromMessage(ok, null, NONCE, known)).toBeNull();
    expect(highlightMessage(NONCE, 'a"]', true).id).toBeNull();
  });
});

describe('v0.7 undo coalescing and dirty state', () => {
  const textComp = () => newComponent('text') as Extract<Component, { type: 'text' }>;

  it('textEditKey: one changed string leaf only', () => {
    const c = textComp();
    expect(textEditKey(c, { ...c, text: 'x' })).toBe(`${c.id}:/text`);
    expect(textEditKey(c, c)).toBeNull();
    expect(textEditKey(undefined, c)).toBeNull();
    const t = newComponent('timeline') as Extract<Component, { type: 'timeline' }>;
    const step = t.steps[0]!;
    expect(textEditKey(t, { ...t, steps: [{ ...step, title: 'New' }, ...t.steps.slice(1)] })).toBe(`${t.id}:/steps/0/title`);
    expect(textEditKey(t, { ...t, steps: [...t.steps, { title: 'x', status: 'pending', date: '', description: '' }] })).toBeNull();
    expect(textEditKey(t, { ...t, caption: 'a', steps: [{ ...step, title: 'b' }, ...t.steps.slice(1)] })).toBeNull();
  });

  function typeInto(h: ReturnType<typeof initHistory>, c: Extract<Component, { type: 'text' }>, text: string, t0: number, gap: number) {
    let cur = c;
    let s = h;
    for (let i = 1; i <= text.length; i++) {
      const next = { ...cur, text: text.slice(0, i) };
      s = historyReducer(s, { type: 'update', component: next, coalesceKey: textEditKey(cur, next), at: t0 + i * gap });
      cur = next;
    }
    return s;
  }

  it('a typed sentence is one undo step; a pause, another field or end-typing splits', () => {
    const c = textComp();
    let h = initHistory({ ...emptyProject(), page: { ...emptyProject().page, components: [c] } });
    h = typeInto(h, c, 'Hello world, this is one sentence.', 1000, 50);
    expect(h.past).toHaveLength(1);
    h = historyReducer(h, { type: 'undo' });
    expect((h.present.page.components[0] as typeof c).text).toBe(c.text);
    h = historyReducer(h, { type: 'redo' });
    expect((h.present.page.components[0] as typeof c).text).toBe('Hello world, this is one sentence.');

    const cur = h.present.page.components[0] as typeof c;
    const a = { ...cur, text: cur.text + '!' };
    h = historyReducer(h, { type: 'update', component: a, coalesceKey: textEditKey(cur, a), at: 100000 });
    const b = { ...a, text: a.text + '!' };
    h = historyReducer(h, { type: 'update', component: b, coalesceKey: textEditKey(a, b), at: 100000 + COALESCE_MS + 1 });
    expect(h.past).toHaveLength(3); // pause split the group
    h = historyReducer(h, { type: 'end-typing' });
    const d = { ...b, text: b.text + '?' };
    h = historyReducer(h, { type: 'update', component: d, coalesceKey: textEditKey(b, d), at: 100000 + COALESCE_MS + 2 });
    expect(h.past).toHaveLength(4); // end-typing (blur) split the group
    h = historyReducer(h, { type: 'add', component: 'text' });
    expect(h.past).toHaveLength(5);
  });

  it('isDirty follows load and mark-saved; history stays bounded', () => {
    let h = initHistory(emptyProject());
    expect(isDirty(h)).toBe(false);
    h = historyReducer(h, { type: 'add', component: 'kpi' });
    expect(isDirty(h)).toBe(true);
    h = historyReducer(h, { type: 'mark-saved' });
    expect(isDirty(h)).toBe(false);
    h = historyReducer(h, { type: 'undo' });
    expect(isDirty(h)).toBe(true);
    h = historyReducer(h, { type: 'load', project: emptyProject() });
    expect(isDirty(h)).toBe(false);
    for (let i = 0; i < 40; i++) h = historyReducer(h, { type: 'add', component: 'text' });
    expect(h.past.length).toBe(30);
  });
});

describe('v0.7 ZERO_DATA_AT_REST: the editor never persists', () => {
  const walk = (dir: string): string[] => readdirSync(dir).flatMap((n) => (statSync(join(dir, n)).isDirectory() ? walk(join(dir, n)) : [join(dir, n)]));
  it.each(walk(join(__dirname, '..', 'src', 'editor')).filter((f) => /\.(ts|tsx)$/.test(f)))('%s uses no browser storage', (f) => {
    const s = readFileSync(f, 'utf8');
    expect(s).not.toMatch(/\b(localStorage|sessionStorage|indexedDB)\b/);
  });
});
