import { useRef, type KeyboardEvent } from 'react';

export type SideTab = 'page' | 'theme' | 'images' | 'data' | 'all';

export function isSideTab(v: unknown): v is SideTab {
  return v === 'page' || v === 'theme' || v === 'images' || v === 'data' || v === 'all';
}

const TABS: { id: SideTab; label: string }[] = [
  { id: 'page', label: 'Page' },
  { id: 'theme', label: 'Theme' },
  { id: 'images', label: 'Images' },
  { id: 'data', label: 'Data' },
  /** Every panel in one scrolling column (the v0.5 layout), for authors who prefer it. */
  { id: 'all', label: 'All' },
];

/** WAI-ARIA tabs (automatic activation): arrow keys, Home and End move between tabs; only the active tab is in the tab order. */
export function SideTabs({ tab, onTab, imageCount, sourceCount }: { tab: SideTab; onTab: (t: SideTab) => void; imageCount: number; sourceCount: number }) {
  const refs = useRef<Record<string, HTMLButtonElement | null>>({});
  const move = (e: KeyboardEvent<HTMLButtonElement>) => {
    const i = TABS.findIndex((t) => t.id === tab);
    const next = e.key === 'ArrowRight' ? (i + 1) % TABS.length : e.key === 'ArrowLeft' ? (i - 1 + TABS.length) % TABS.length : e.key === 'Home' ? 0 : e.key === 'End' ? TABS.length - 1 : -1;
    if (next < 0) return;
    e.preventDefault();
    const id = TABS[next]?.id ?? 'page';
    onTab(id);
    refs.current[id]?.focus();
  };
  const count = (id: SideTab) => (id === 'images' && imageCount > 0 ? imageCount : id === 'data' && sourceCount > 0 ? sourceCount : null);
  return (
    <div className="side-tabs" role="tablist" aria-label="Editor panels">
      {TABS.map((t) => {
        const n = count(t.id);
        return (
          <button
            key={t.id}
            ref={(el) => {
              refs.current[t.id] = el;
            }}
            type="button"
            role="tab"
            id={`tab-${t.id}`}
            aria-selected={tab === t.id}
            aria-controls={t.id === 'all' ? 'tabpanel-page tabpanel-theme tabpanel-images tabpanel-data' : `tabpanel-${t.id}`}
            tabIndex={tab === t.id ? 0 : -1}
            className="side-tab"
            onClick={() => onTab(t.id)}
            onKeyDown={move}
          >
            {t.label}
            {n !== null && <span className="side-tab__count"> ({n})</span>}
          </button>
        );
      })}
    </div>
  );
}
