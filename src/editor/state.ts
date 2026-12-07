import type { Asset } from '../core/assets/schema';
import { replaceAsset } from '../core/assets/replace';
import { mapComponents, newComponent, newId, type Component, type LeafComponent, type Project, type SimpleComponentType } from '../core/project';

export type Action =
  | { type: 'load'; project: Project }
  | { type: 'rename'; name: string }
  | { type: 'page'; patch: Partial<Pick<Project['page'], 'title' | 'lang' | 'accent' | 'theme' | 'assets' | 'exportProfile' | 'liveSources' | 'dataSources'>> }
  | { type: 'add'; component: SimpleComponentType; sectionId?: string }
  | { type: 'insert'; component: Component; sectionId?: string }
  /** v0.8 (D-054): several top-level components in one undo step, at the end or after a top-level component. */
  | { type: 'insert-many'; components: Component[]; afterId?: string }
  | { type: 'update'; component: Component; /** typing group (see textEditKey) */ coalesceKey?: string | null; /** ms timestamp, passed in so the reducer stays pure */ at?: number }
  | { type: 'remove'; id: string }
  | { type: 'duplicate'; id: string }
  | { type: 'move'; id: string; dir: -1 | 1 }
  | { type: 'move-into-section'; id: string; sectionId: string }
  | { type: 'move-out-of-section'; id: string }
  | { type: 'unwrap-section'; id: string }
  /** v0.7: swap one image for another everywhere it is used (one undo step). */
  | { type: 'replace-asset'; fromId: string; asset: Asset }
  | { type: 'replace-page'; patch: Pick<Project['page'], 'components' | 'dataSources'> };

export type HistoryAction = Action | { type: 'undo' } | { type: 'redo' } | { type: 'mark-saved' } | { type: 'end-typing' };

export interface HistoryState {
  past: Project[];
  present: Project;
  future: Project[];
  /** Last loaded or saved project (reference equality; nothing is persisted). */
  saved: Project;
  /** Open typing group for undo coalescing, or null. */
  typing: { key: string; at: number } | null;
}

const MAX_HISTORY = 30;

function cloneWithFreshIds(c: Component): Component {
  if (c.type === 'section') {
    return { ...c, id: newId(), children: c.children.map((ch) => ({ ...ch, id: newId() })) };
  }
  return { ...c, id: newId() };
}

function moveInArray<T extends { id: string }>(arr: readonly T[], id: string, dir: -1 | 1): T[] | null {
  const i = arr.findIndex((c) => c.id === id);
  const j = i + dir;
  if (i < 0 || j < 0 || j >= arr.length) return null;
  const next = [...arr];
  const a = next[i] as T;
  next[i] = next[j] as T;
  next[j] = a;
  return next;
}

export function reducer(state: Project, action: Action): Project {
  const comps = state.page.components;
  const withComps = (components: Component[]): Project => ({ ...state, page: { ...state.page, components } });
  switch (action.type) {
    case 'load':
      return action.project;
    case 'rename':
      return { ...state, name: action.name };
    case 'page':
      return { ...state, page: { ...state.page, ...action.patch } };
    case 'replace-asset':
      return replaceAsset(state, action.fromId, action.asset);
    case 'replace-page':
      return { ...state, page: { ...state.page, components: action.patch.components, dataSources: action.patch.dataSources } };
    case 'add': {
      const created = newComponent(action.component);
      if (action.sectionId && created.type !== 'section') {
        return withComps(
          comps.map((c) => (c.id === action.sectionId && c.type === 'section' ? { ...c, children: [...c.children, created] } : c)),
        );
      }
      return withComps([...comps, created]);
    }
    case 'insert': {
      if (action.sectionId && action.component.type !== 'section') {
        const leaf = action.component;
        return withComps(
          comps.map((c) => (c.id === action.sectionId && c.type === 'section' ? { ...c, children: [...c.children, leaf] } : c)),
        );
      }
      return withComps([...comps, action.component]);
    }
    case 'insert-many': {
      if (action.components.length === 0) return state;
      const at = action.afterId ? comps.findIndex((c) => c.id === action.afterId) : -1;
      if (at < 0) return withComps([...comps, ...action.components]);
      return withComps([...comps.slice(0, at + 1), ...action.components, ...comps.slice(at + 1)]);
    }
    case 'update':
      return withComps(mapComponents(comps, (c) => (c.id === action.component.id ? action.component : c)));
    case 'remove':
      return withComps(
        comps
          .filter((c) => c.id !== action.id)
          .map((c) => (c.type === 'section' ? { ...c, children: c.children.filter((ch) => ch.id !== action.id) } : c)),
      );
    case 'duplicate': {
      const topIdx = comps.findIndex((c) => c.id === action.id);
      if (topIdx >= 0) {
        const copy = cloneWithFreshIds(comps[topIdx] as Component);
        const next = [...comps];
        next.splice(topIdx + 1, 0, copy);
        return withComps(next);
      }
      return withComps(
        comps.map((c) => {
          if (c.type !== 'section') return c;
          const idx = c.children.findIndex((ch) => ch.id === action.id);
          if (idx < 0) return c;
          const copy = cloneWithFreshIds(c.children[idx] as LeafComponent) as LeafComponent;
          const children = [...c.children];
          children.splice(idx + 1, 0, copy);
          return { ...c, children };
        }),
      );
    }
    case 'move': {
      const topMoved = moveInArray(comps, action.id, action.dir);
      if (topMoved) return withComps(topMoved);
      return withComps(
        comps.map((c) => {
          if (c.type !== 'section') return c;
          const moved = moveInArray(c.children, action.id, action.dir);
          return moved ? { ...c, children: moved } : c;
        }),
      );
    }
    case 'move-into-section': {
      const target = comps.find((c) => c.id === action.sectionId && c.type === 'section');
      const item = comps.find((c) => c.id === action.id);
      if (!item || item.type === 'section' || !target || target.type !== 'section' || target.children.length >= 50) return state;
      const leaf: LeafComponent = item;
      return withComps(
        comps
          .filter((c) => c.id !== action.id)
          .map((c) => (c.id === action.sectionId && c.type === 'section' ? { ...c, children: [...c.children, leaf] } : c)),
      );
    }
    case 'move-out-of-section': {
      const parentIdx = comps.findIndex((c) => c.type === 'section' && c.children.some((ch) => ch.id === action.id));
      if (parentIdx < 0) return state;
      const parent = comps[parentIdx];
      if (!parent || parent.type !== 'section') return state;
      const child = parent.children.find((ch) => ch.id === action.id);
      if (!child) return state;
      const nextParent: Component = { ...parent, children: parent.children.filter((ch) => ch.id !== action.id) };
      const next = [...comps];
      next.splice(parentIdx, 1, nextParent, child);
      return withComps(next);
    }
    case 'unwrap-section': {
      const idx = comps.findIndex((c) => c.id === action.id && c.type === 'section');
      if (idx < 0) return state;
      const sec = comps[idx];
      if (!sec || sec.type !== 'section') return state;
      const next = [...comps];
      next.splice(idx, 1, ...sec.children);
      return withComps(next);
    }
  }
}

/** Rapid text edits to the same field within this window are one undo step (v0.7). */
export const COALESCE_MS = 1000;

/**
 * Key for coalescing an `update` (v0.7): `<componentId>:<path>` when exactly one string leaf changed between the two
 * versions of the component (typing in a text field), otherwise null (structural or multi-field changes are their own
 * undo step).
 */
export function textEditKey(prev: Component | null | undefined, next: Component): string | null {
  if (!prev || prev.id !== next.id || prev.type !== next.type) return null;
  const changed: string[] = [];
  const walk = (a: unknown, b: unknown, path: string): void => {
    if (changed.length > 1 || Object.is(a, b)) return;
    if (typeof a === 'string' && typeof b === 'string') {
      changed.push(path);
      return;
    }
    if (Array.isArray(a) && Array.isArray(b) && a.length === b.length) {
      a.forEach((x, i) => walk(x, b[i], `${path}/${i}`));
      return;
    }
    if (a && b && typeof a === 'object' && typeof b === 'object' && !Array.isArray(a) && !Array.isArray(b)) {
      const ka = Object.keys(a);
      const kb = Object.keys(b);
      if (ka.length !== kb.length || ka.some((k) => !Object.prototype.hasOwnProperty.call(b, k))) {
        changed.push('', '');
        return;
      }
      for (const k of ka) walk((a as Record<string, unknown>)[k], (b as Record<string, unknown>)[k], `${path}/${k}`);
      return;
    }
    changed.push('', '');
  };
  walk(prev, next, '');
  return changed.length === 1 ? `${next.id}:${changed[0]}` : null;
}

export function initHistory(initial: Project): HistoryState {
  return { past: [], present: initial, future: [], saved: initial, typing: null };
}

/** True when the current project differs from the last loaded or saved one (drives the beforeunload warning). */
export function isDirty(state: HistoryState): boolean {
  return state.present !== state.saved;
}

/**
 * Bounded in-memory undo/redo wrapper. Loading a project resets history so prior projects never linger. Consecutive
 * `update`s with the same `coalesceKey` inside COALESCE_MS replace the present without a new undo step.
 */
export function historyReducer(state: HistoryState, action: HistoryAction): HistoryState {
  if (action.type === 'undo') {
    if (state.past.length === 0) return state;
    const prev = state.past[state.past.length - 1] as Project;
    return {
      ...state,
      past: state.past.slice(0, -1),
      present: prev,
      future: [state.present, ...state.future].slice(0, MAX_HISTORY),
      typing: null,
    };
  }
  if (action.type === 'redo') {
    if (state.future.length === 0) return state;
    const next = state.future[0] as Project;
    return {
      ...state,
      past: [...state.past, state.present].slice(-MAX_HISTORY),
      present: next,
      future: state.future.slice(1),
      typing: null,
    };
  }
  if (action.type === 'load') {
    return { past: [], present: action.project, future: [], saved: action.project, typing: null };
  }
  if (action.type === 'mark-saved') {
    return state.saved === state.present ? state : { ...state, saved: state.present };
  }
  if (action.type === 'end-typing') {
    return state.typing === null ? state : { ...state, typing: null };
  }
  const next = reducer(state.present, action);
  if (next === state.present) return state;
  const key = action.type === 'update' ? (action.coalesceKey ?? null) : null;
  const at = action.type === 'update' ? (action.at ?? 0) : 0;
  if (key !== null && state.typing !== null && state.typing.key === key && at >= state.typing.at && at - state.typing.at <= COALESCE_MS) {
    return { ...state, present: next, future: [], typing: { key, at } };
  }
  return {
    ...state,
    past: [...state.past, state.present].slice(-MAX_HISTORY),
    present: next,
    future: [],
    typing: key !== null ? { key, at } : null,
  };
}
