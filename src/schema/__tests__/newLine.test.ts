import { SAMPLE_COLUMNS } from '../../testing/fakeList';
import type { LocalItem } from '../../db/repositories/items';
import { buildSchema } from '../columnMapper';
import { blankValues, copyValues, draftProblems, insertValues, lineLabel } from '../newLine';
import { formToGraphCreate } from '../values';

const schema = buildSchema([...SAMPLE_COLUMNS, { name: 'AWB', displayName: 'Outbound AWB #', text: {}, required: true }]);
const ctx = { timeZone: 'America/Los_Angeles', people: {} };
const item = {
  localId: 'L1',
  fields: { Title: '901', _x0077_tp0: 3, Customer: 'Rigen Pharma', Status: 'Active', ProductName: 'Drug A', CustomerPO: 'PO-77', AWB: 'A1' },
} as unknown as LocalItem;
const def = (n: string) => schema.byName[n]!;

describe('new line in the table', () => {
  it('copies the shown columns plus the PO, with the next line number', () => {
    const v = copyValues(item, [def('Status'), def('ProductName')], schema, ctx);
    expect(v.Title).toBe('901');
    expect(v.Customer).toBe('Rigen Pharma');
    expect(v._x0077_tp0).toBe('4');
    expect(v.Status).toBe('Active');
    expect(v.ProductName).toBe('Drug A');
    // Columns not shown in the table are not copied.
    expect(v.CustomerPO).toBe('');
    expect(v.AWB).toBe('');
    const fields = formToGraphCreate(v, schema, ctx);
    expect(fields).toMatchObject({ Title: '901', Customer: 'Rigen Pharma', Status: 'Active', ProductName: 'Drug A' });
    expect(fields).not.toHaveProperty('CustomerPO');
  });

  it('says which required columns are missing, in the table or not shown', () => {
    const blank = blankValues(schema);
    expect(draftProblems(blank, schema, [def('AWB')]).cell.AWB).toMatch(/required/);
    expect(draftProblems(blank, schema, [def('Status')]).hidden).toEqual(['Outbound AWB #']);
    expect(draftProblems({ ...blank, AWB: 'X', _x0077_tp0: 'abc' }, schema, [def('_x0077_tp0')]).cell._x0077_tp0).toMatch(/number/);
  });

  it('inserts an empty line in the same PO', () => {
    const v = insertValues(item, schema, ctx);
    expect(v.Title).toBe('901');
    expect(v.Customer).toBe('Rigen Pharma');
    expect(v._x0077_tp0).toBe('');
    expect(v.Status).toBe('');
    expect(lineLabel(item, schema, ctx)).toBe('Folder 901, line 3');
  });
});
