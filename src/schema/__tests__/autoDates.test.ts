import { applyAutoDates, autoDateDefs } from '../autoDates';
import { buildSchema } from '../columnMapper';
import { SAMPLE_COLUMNS } from '../../testing/fakeList';
import type { FormValues } from '../values';

const schema = buildSchema([
  ...SAMPLE_COLUMNS,
  { name: 'CustomerPODate', displayName: 'CUSTOMER PO DATE', dateTime: { format: 'dateOnly' } },
  { name: 'SO', displayName: 'JRS PI/SO#', text: {} },
  { name: 'SODate', displayName: 'ACTUAL SO DATE', dateTime: { format: 'dateTime' } },
  { name: 'Invoice', displayName: 'JRS INVOICE#', text: {} },
  { name: 'InvoiceDate', displayName: 'JRS INVOICE DATE', dateTime: { format: 'dateOnly' } },
]);
const TZ = 'America/Los_Angeles';
// 2 Dec 2026, 10:00 in Los Angeles.
const NOW = Date.parse('2026-12-02T18:00:00Z');
const blank: FormValues = { CustomerPO: '', CustomerPODate: null, SO: '', SODate: '', Invoice: '', InvoiceDate: null };
const type = (initial: FormValues, prev: FormValues, field: string, value: string) => applyAutoDates(initial, prev, { ...prev, [field]: value }, schema, TZ, NOW);

describe('automatic dates', () => {
  it('fills the date with today when the PO, SO or invoice number is first entered', () => {
    expect(type(blank, blank, 'CustomerPO', 'P').CustomerPODate).toBe('2026-12-02');
    expect(type(blank, blank, 'Invoice', 'I').InvoiceDate).toBe('2026-12-02');
    // A date-and-time column gets the start of today in the site time zone.
    expect(type(blank, blank, 'SO', 'S').SODate).toBe('2026-12-02T08:00:00Z');
  });

  it('keeps a date that is already there, and later typing does not change it', () => {
    const withDate = { ...blank, CustomerPODate: '2026-11-01' };
    expect(type(withDate, withDate, 'CustomerPO', 'P').CustomerPODate).toBe('2026-11-01');
    const typed = { ...blank, CustomerPO: 'P', CustomerPODate: '2026-11-20' };
    expect(type(blank, typed, 'CustomerPO', 'PO1').CustomerPODate).toBe('2026-11-20');
  });

  it('never changes or clears a date', () => {
    const filled = type(blank, blank, 'CustomerPO', 'P');
    expect(type(blank, filled, 'CustomerPO', '').CustomerPODate).toBe('2026-12-02');
    const saved = { ...blank, CustomerPO: 'P', CustomerPODate: '2026-11-01' };
    expect(type(saved, saved, 'CustomerPO', '').CustomerPODate).toBe('2026-11-01');
    // A saved date that is cleared by hand while editing is not refilled.
    const cleared = { ...saved, CustomerPO: '', CustomerPODate: null };
    expect(type(saved, cleared, 'CustomerPO', 'X').CustomerPODate).toBeNull();
  });

  it('lists the date columns it fills', () => {
    expect(autoDateDefs(schema).map((d) => d.name)).toEqual(['CustomerPODate', 'SODate', 'InvoiceDate']);
  });
});
