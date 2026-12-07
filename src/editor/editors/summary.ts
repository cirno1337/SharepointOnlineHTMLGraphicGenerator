import type { Component } from '../../core/project';

/** Short label of a component for headings and lists. */
export function componentSummaryLabel(c: Component): string {
  switch (c.type) {
    case 'heading':
      return `H${c.level}: ${c.text || 'untitled'}`;
    case 'text':
      return c.text.slice(0, 30) || 'Text';
    case 'callout':
      return c.tone;
    case 'link':
      return c.text || 'Link';
    case 'stamp':
      return 'Export info';
    case 'kpi':
      return c.label || 'KPI';
    case 'table':
      return c.caption || 'Table';
    case 'liveKpi':
      return c.label || 'Live KPI';
    case 'timeline':
      return c.caption || 'Timeline';
    case 'section':
      return c.title || c.layout;
    case 'hero':
      return c.title || 'Hero';
    case 'linkCards':
      return c.title || 'Link cards';
    case 'accordion':
      return c.title || 'Accordion';
    case 'image':
      return c.alt || 'Image';
    case 'dataTable':
      return c.caption || 'Data table';
    case 'dataKpi':
      return c.label || 'Data KPI';
    case 'dataCards':
      return c.caption || 'Data cards';
    case 'dataChart':
      return c.caption || 'Data chart';
  }
}
