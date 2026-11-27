import type { Dashboard, Parameter } from '@tableau/extensions-api-types';
import { displayValue } from './sheets';

export interface ParameterValue {
  name: string;
  id?: string; // stable across renames (compatibility check)
  value: string;
  dataType: string;
}

// Parameters are workbook-wide; asking the dashboard returns the ones it uses.
export async function readParameters(dashboard: Dashboard): Promise<{ values: ParameterValue[]; raw: Parameter[] }> {
  const raw = await dashboard.getParametersAsync();
  const values = raw
    .map((p) => ({ name: p.name, id: p.id, value: displayValue(p.currentValue), dataType: String(p.dataType) }))
    .sort((a, b) => a.name.localeCompare(b.name));
  return { values, raw };
}
