import { describe, expect, it } from 'vitest';
import { interactiveTableState, type CellCache } from '../src/core/data/interactiveTable';
import type { StudioRecord } from '../src/core/data/types';
import { field, listSchema } from './listLiveFixtures';

const schema = listSchema([
  field('Title', 'text'),
  field('Status', 'choice'),
  field('Amount', 'number'),
  field('DueDate', 'date'),
  field('Secret', 'text'),
]);

const visibleFields = schema.fields.filter((f) => f.internalName !== 'Secret');

function syntheticRows(n: number): StudioRecord[] {
  const statuses = ['Open', 'In progress', 'Blocked', 'Done'];
  return Array.from({ length: n }, (_, i) => ({
    id: String(i + 1),
    values: {
      Title: `Work item ${String(i + 1).padStart(4, '0')}`,
      Status: statuses[i % statuses.length] ?? 'Open',
      Amount: (i * 17) % 1000,
      DueDate: `2026-${String((i % 12) + 1).padStart(2, '0')}-${String((i % 28) + 1).padStart(2, '0')}`,
      Secret: `HIDDEN_SECRET_${i}`,
    },
  }));
}

describe('Interactive table scale, isolation & features (TP-006)', () => {
  it.each([25, 500, 2000])('handles %d synthetic rows with search, clear, sort, pagination, and zero unapproved field access', (count) => {
    const records = syntheticRows(count);
    const cache: CellCache = new WeakMap();

    const t0 = performance.now();
    const initial = interactiveTableState(records, visibleFields, schema, { search: '', page: 1, pageSize: 25 }, 'en', cache);
    expect(initial.total).toBe(count);
    expect(initial.matched).toBe(count);
    expect(initial.rows).toHaveLength(25);
    expect(initial.pageCount).toBe(Math.ceil(count / 25));

    // Unapproved field "Secret" never appears in rendered rows
    expect(JSON.stringify(initial.rows)).not.toContain('HIDDEN_SECRET_');

    // Search for a unique item
    const found = interactiveTableState(records, visibleFields, schema, { search: '0024', page: 1, pageSize: 10 }, 'en', cache);
    expect(found.matched).toBe(1);
    expect(found.rows[0]?.[0]).toBe('Work item 0024');
    expect(found.status).toContain('matching row');

    // Empty search result
    const empty = interactiveTableState(records, visibleFields, schema, { search: 'NO_SUCH_RECORD_XYZ', page: 1, pageSize: 10 }, 'en', cache);
    expect(empty.matched).toBe(0);
    expect(empty.rows).toHaveLength(0);
    expect(empty.status).toBe('No rows match the search.');

    // Sort descending on Amount and paginate to last page (page size 50)
    const sorted = interactiveTableState(
      records,
      visibleFields,
      schema,
      { search: '', sort: { field: 'Amount', direction: 'desc' }, page: Math.ceil(count / 50), pageSize: 50 },
      'en',
      cache,
    );
    expect(sorted.columns.find((c) => c.name === 'Amount')?.sort).toBe('descending');
    expect(sorted.page).toBe(Math.ceil(count / 50));

    // Trying to sort by unapproved field "Secret" is ignored
    const blockedSort = interactiveTableState(records, visibleFields, schema, { search: '', sort: { field: 'Secret', direction: 'asc' }, page: 1, pageSize: 10 }, 'en', cache);
    expect(blockedSort.columns.some((c) => c.sort)).toBe(false);

    const elapsedMs = performance.now() - t0;
    expect(elapsedMs).toBeLessThan(1000);
  });
});
