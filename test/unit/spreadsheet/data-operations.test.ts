import assert from 'assert';
import { allWritesFailed, buildRowUpdateBody } from '../../../src/spreadsheet/data-operations.ts';

describe('buildRowUpdateBody', () => {
  it('quotes the tab title in each A1 range', () => {
    const body = buildRowUpdateBody("Q1 'draft'", [{ row: ['a', 1], existingRowIndex: 3 }], 2, 'RAW');
    assert.deepStrictEqual(body, { valueInputOption: 'RAW', data: [{ range: "'Q1 ''draft'''!A3:B3", majorDimension: 'ROWS', values: [['a', 1]] }] });
  });
});

describe('allWritesFailed', () => {
  it('is true when only errors came back', () => {
    assert.strictEqual(allWritesFailed({ updatedRows: 0, inserted: [], rowsSkipped: 0, errors: ['Batch 1 append failed: quota'] }), true);
  });

  it('is false when some rows were written or there were no errors', () => {
    assert.strictEqual(allWritesFailed({ updatedRows: 1, inserted: [], rowsSkipped: 0, errors: ['x'] }), false);
    assert.strictEqual(allWritesFailed({ updatedRows: 0, inserted: ['k'], rowsSkipped: 0, errors: ['x'] }), false);
    assert.strictEqual(allWritesFailed({ updatedRows: 0, inserted: [], rowsSkipped: 2 }), false);
  });
});
