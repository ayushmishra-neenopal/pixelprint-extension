import type {
  CategoricalFilter,
  Dashboard,
  Filter,
  HierarchicalFilter,
  RangeFilter,
  RelativeDateFilter,
} from '@tableau/extensions-api-types';
import { displayValue } from './sheets';

export interface AppliedFilter {
  field: string;
  fieldId: string; // stable across caption renames (compatibility check)
  kind: string; // categorical | range | relative-date | hierarchical
  description: string; // human text for the report's "Filters applied" block
  isAll: boolean; // nothing actually filtered out
  sheets: string[]; // worksheets this filter affects
}

// A dashboard filter shown once usually applies to several sheets, and Tableau
// reports it once per sheet. Merge identical ones so the report lists each only once;
// two sheets with their own filter on the same field but a different selection stay separate.
// `together`: every sheet is asked at once (an export, waiting on the answer), not one after another;
// the answers are still taken in sheet order, so the list and the first error are the same.
export async function readFilters(dashboard: Dashboard, together = false): Promise<AppliedFilter[]> {
  const byField = new Map<string, AppliedFilter>();

  const sheets = dashboard.worksheets;
  const asked = together ? sheets.map((sheet) => sheet.getFiltersAsync()) : undefined;
  // a sheet after a failing one is still answered: nobody waits for it, so nothing is reported
  asked?.forEach((p) => p.catch(() => undefined));
  for (const [i, sheet] of sheets.entries()) {
    const filters = await (asked ? asked[i] : sheet.getFiltersAsync());
    for (const filter of filters) {
      const described = describe(filter);
      const key = `${filter.fieldName}|${filter.filterType}|${described.description}`;
      const existing = byField.get(key);
      if (existing) {
        if (!existing.sheets.includes(sheet.name)) existing.sheets.push(sheet.name);
        continue;
      }
      byField.set(key, { ...described, sheets: [sheet.name] });
    }
  }

  return [...byField.values()].sort((a, b) => Number(a.isAll) - Number(b.isAll) || a.field.localeCompare(b.field));
}

function describe(filter: Filter): Omit<AppliedFilter, 'sheets'> {
  const base = { field: filter.fieldName, fieldId: filter.fieldId, kind: String(filter.filterType) };

  switch (filter.filterType) {
    case tableau.FilterType.Categorical: {
      const f = filter as CategoricalFilter;
      if (f.isAllSelected) return { ...base, description: 'All', isAll: true };
      const values = f.appliedValues.map(displayValue);
      const list = summariseList(values);
      return { ...base, description: f.isExcludeMode ? `Excluding ${list}` : list, isAll: false };
    }
    case tableau.FilterType.Range: {
      const f = filter as RangeFilter;
      const nulls = f.includeNullValues ? ' (incl. nulls)' : '';
      return { ...base, description: `${displayValue(f.minValue)} to ${displayValue(f.maxValue)}${nulls}`, isAll: false };
    }
    case tableau.FilterType.RelativeDate: {
      const f = filter as RelativeDateFilter;
      const n = f.rangeN ? ` ${f.rangeN}` : '';
      return { ...base, description: `${f.rangeType}${n} ${f.periodType}(s) from ${displayValue(f.anchorDate)}`, isAll: false };
    }
    case tableau.FilterType.Hierarchical: {
      const f = filter as HierarchicalFilter;
      if (f.isAllSelected) return { ...base, description: 'All', isAll: true };
      return { ...base, description: summariseList(f.appliedValues.map((v) => v.hierarchicalPath)), isAll: false };
    }
    default:
      return { ...base, description: '(unsupported filter type)', isAll: false };
  }
}

function summariseList(values: string[], max = 8): string {
  if (values.length === 0) return '(none)';
  if (values.length <= max) return values.join(', ');
  return `${values.slice(0, max).join(', ')} … +${values.length - max} more`;
}
