import { reconcile } from '../report/compat';
import { defaultTemplate, type Inventory } from '../report/template';
import type { ConfigureRequest } from './protocol';

// Shape of the sample dashboard, used when the dialog is opened outside Tableau (development).
// It replays "someone edited the workbook after the template was saved", so the dialog shows
// every compatibility case (4d): automatic renames, orphans with suggestions, a type change.

const DS = '[federated.0ipqc771wo6j2f19jlsvm0v4zetu]';

function before(): Inventory {
  return {
    dashboard: 'Closing Ledger Balances and Daily Cashflow',
    sheets: [
      {
        name: 'Balance and Cashflow Over Time',
        zoneId: 10,
        // field names exactly as Tableau's summary data reports them (Phase 1 CSV header)
        columns: [
          { name: '.Grp As Of Date', id: `${DS}.[none:.Grp As Of Date:ok]`, dataType: 'date' },
          { name: 'Currency Code', id: `${DS}.[none:Currency Code:nk]`, dataType: 'string' },
          { name: 'Measure Names', id: `${DS}.[:Measure Names]`, dataType: 'string' },
          { name: 'Type Code Description', id: `${DS}.[none:Type Code Description:nk]`, dataType: 'string' },
          { name: 'AGG(Amount (chg from prior day))', id: `${DS}.[usr:Calculation_1:qk]`, dataType: 'float' },
          { name: 'AGG(Amount (densified))', id: `${DS}.[usr:Calculation_2:qk]`, dataType: 'float' },
          { name: 'AGG(Amount USD (chg from prior day))', id: `${DS}.[usr:Calculation_3:qk]`, dataType: 'float' },
          { name: 'AGG(Amount USD (densified))', id: `${DS}.[usr:Calculation_4:qk]`, dataType: 'float' },
          { name: 'AGG(Positive/Negative CF Chg From Prior Day)', id: `${DS}.[usr:Calculation_5:nk]`, dataType: 'string' },
        ],
      },
      {
        name: 'Daily Summary Table',
        zoneId: 13,
        columns: [
          { name: 'File Bank', id: `${DS}.[none:File_Bank:nk]`, dataType: 'string' },
          { name: 'SUM(Amount USD)', id: `${DS}.[sum:Amount USD:qk]`, dataType: 'float' },
        ],
      },
      { name: 'Closing Ledger About', zoneId: 11, columns: [{ name: 'SUM(Number of Records)', id: `${DS}.[sum:Number of Records:qk]`, dataType: 'int' }] },
      { name: 'Learn More', zoneId: 12, columns: [{ name: 'Learn More', id: `${DS}.[none:Learn More:nk]`, dataType: 'string' }] },
    ],
    filters: [
      { field: '.Grp As Of Date', id: `${DS}.[.Grp As Of Date]`, sheets: ['Balance and Cashflow Over Time'] },
      { field: 'Currency Code', id: `${DS}.[Currency Code]`, sheets: ['Balance and Cashflow Over Time'] },
      { field: 'Type Code Description', id: `${DS}.[Type Code Description]`, sheets: ['Balance and Cashflow Over Time'] },
      { field: 'File Bank', id: `${DS}.[File_Bank]`, sheets: ['Balance and Cashflow Over Time', 'Daily Summary Table'] },
    ],
    parameters: [
      { name: 'Select Dimension', id: '[Parameters].[Parameter 1]', value: 'Currency' },
      { name: 'Date Range Start', id: '[Parameters].[Parameter 2]', value: '01-Jan-17' },
      { name: 'Date Range End', id: '[Parameters].[Parameter 3]', value: '31-Jan-17' },
    ],
  };
}

export function sampleRequest(): ConfigureRequest {
  // 1. The template as the author saved it, with some custom settings.
  const old = before();
  const saved = defaultTemplate(old);
  saved.revision = 7;
  saved.savedAt = '2026-11-04T12:00:00Z';
  const cols = saved.sheets[0].columns;
  Object.assign(cols.find((c) => c.name === 'Measure Names')!, { show: false });
  Object.assign(cols.find((c) => c.name === 'AGG(Amount (densified))')!, { label: 'Balance', format: 'cur2', symbol: '€' });
  Object.assign(cols.find((c) => c.name === 'Type Code Description')!, { label: 'Type' });
  Object.assign(cols.find((c) => c.name === 'AGG(Amount USD (densified))')!, { format: 'cur2' });
  saved.sheets[1].title = 'Summary by bank';
  saved.filters['File Bank'].label = 'Bank';
  saved.parameters['Select Dimension'].show = true;
  saved.parameters['Date Range Start'].show = true;

  // 2. The workbook after someone edited it.
  const now = before();
  const balance = now.sheets[0].columns;
  balance[5].name = 'AGG(Closing Balance)'; // caption renamed, same field id → automatic
  balance[3] = { name: 'Type Code Desc', id: `${DS}.[none:Type Code Desc:nk]`, dataType: 'string' }; // field replaced → suggestion
  balance[7].dataType = 'string'; // calculation changed to return text → type change
  now.sheets[1] = { ...now.sheets[1], name: 'Daily Summary (by Bank)', zoneId: 21 }; // sheet removed and re-added → included sheet missing
  now.sheets[3].name = 'Learn More & Help'; // sheet renamed, same zone → automatic
  now.filters[3] = { field: 'Bank Name', id: `${DS}.[Bank Name]`, sheets: ['Balance and Cashflow Over Time'] };
  now.parameters[0] = { name: 'Choose Dimension', id: '[Parameters].[Parameter 9]', value: 'Currency' };
  now.parameters[1].name = 'Period Start'; // renamed, same id → automatic

  const { template, report } = reconcile(saved, now);
  return { template, inventory: now, report };
}
