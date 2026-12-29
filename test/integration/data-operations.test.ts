import '../lib/env-loader.ts';
import { type sheets_v4, sheets as sheetsApi } from '@googleapis/sheets';
import type { Logger } from '@mcp-z/oauth-google';
import assert from 'assert';
import { allWritesFailed, appendRows, performBatchUpdates, snapshotHeaderAndKeys, snapshotHeaderKeysAndPositions, upsertByKey } from '../../src/spreadsheet/data-operations.ts';
import { ensureTabAndHeaders } from '../../src/spreadsheet/sheet-operations.ts';
import createMiddlewareContext from '../lib/create-middleware-context.ts';
import { addTestTabs, deleteTestTabs, sharedSpreadsheet, type TestTab } from '../lib/spreadsheet-helpers.ts';

describe('data-operations', () => {
  let auth: Awaited<ReturnType<typeof createMiddlewareContext>>['auth'];
  let logger: Logger;
  let sheets: sheets_v4.Sheets;

  before(async () => {
    const middlewareContext = await createMiddlewareContext();
    auth = middlewareContext.auth;
    logger = middlewareContext.logger;
    sheets = sheetsApi({ version: 'v4', auth: auth });
  });

  it('integration: ensureTabAndHeaders + appendRows', async () => {
    // Exercises the helpers on this file's own tab of the shared spreadsheet, then removes the tab.
    const spreadsheetId = await sharedSpreadsheet();
    const [tab] = await addTestTabs(spreadsheetId, ['DataOperations']);
    assert.ok(tab, 'failed to add test tab');

    try {
      const sheetTitle = tab.title;

      // 1) ensure headers (no requiredHeader provided -> default header will be used)
      const { header: header1, keySet: ks1 } = await ensureTabAndHeaders(sheets, { spreadsheetId, sheetTitle });
      assert.ok(Array.isArray(header1));
      assert.ok(ks1 instanceof Set);
      // initially there should be no keys
      assert.strictEqual(ks1.size, 0);

      // 2) append two rows
      const rows = [
        ['mid1', 'gmail', 't1'],
        ['mid2', 'gmail', 't2'],
      ];
      const appendRes = await appendRows(sheets, { spreadsheetId, sheetTitle, rows, keyColumns: ['id', 'provider'], logger: logger });
      // expect 2 rows inserted
      assert.strictEqual(appendRes.updatedRows, 2);
      assert.deepStrictEqual(appendRes.inserted.length, 2);

      // 3) re-run ensureTabAndHeaders to build keySet from existing rows
      const { header: header2, keySet: ks2 } = await ensureTabAndHeaders(sheets, { spreadsheetId, sheetTitle, keyColumns: ['id', 'provider'] });
      assert.ok(Array.isArray(header2));
      // keySet should now contain two keys
      assert.strictEqual(ks2.size >= 2, true);
      assert.ok(ks2.has('gmail\\mid1'), 'expected key gmail\\mid1');
      assert.ok(ks2.has('gmail\\mid2'), 'expected key gmail\\mid2');

      // 4) appendRows with keySet should skip duplicates
      const moreRows = [
        ['mid1', 'gmail', 't1-dup'],
        ['mid3', 'gmail', 't3'],
      ];
      const appendRes2 = await appendRows(sheets, { spreadsheetId, sheetTitle, rows: moreRows, keySet: ks2, keyColumns: ['id', 'provider'], logger: logger });
      // Only mid3 should be inserted
      assert.strictEqual(appendRes2.updatedRows, 1);
      assert.deepStrictEqual(appendRes2.inserted, ['gmail\\mid3']);
    } finally {
      await deleteTestTabs(spreadsheetId, [tab.gid]);
    }
  });

  it('integration: keyed rows across chunks, duplicates, batch writes, a missing tab and a refused append', async () => {
    // KeysBig: 3001-row grid, so the last 1000-row chunk (2002-3001) ends exactly at the grid edge and an extra read would start past it.
    //   rows 2-1006: 1005 keys k0..k1004; rows 1007-2007: 1001 blank rows (longer than one chunk); rows 2008-3001: 994 keys b0..b993.
    // KeysSmall: header id, group, note; "group" holds g1 twice (rows 2 and 4), "id" is unique.
    // Calls: 1 tabs, 1 fill, 5 big scan, 3 duplicate, 3 snapshotHeaderAndKeys, 3 ensureTabAndHeaders, 2 batch writes,
    //        6 refused upsert, 3 missing tab, 1 read-back, 1 tab removal = 29.
    const spreadsheetId = await sharedSpreadsheet();
    const [big, small] = (await addTestTabs(spreadsheetId, ['KeysBig', 'KeysSmall'])) as [TestTab, TestTab];
    const text = (stringValue: string) => ({ userEnteredValue: { stringValue } });
    const bigKeys: Array<[string, number]> = [];
    for (let i = 0; i < 1005; i++) bigKeys.push([`k${i}`, i + 2]);
    for (let i = 0; i < 994; i++) bigKeys.push([`b${i}`, i + 2008]);

    try {
      await sheets.spreadsheets.batchUpdate({
        spreadsheetId,
        requestBody: {
          requests: [
            { updateSheetProperties: { properties: { sheetId: big.sheetId, gridProperties: { rowCount: 3001 } }, fields: 'gridProperties.rowCount' } },
            { updateCells: { start: { sheetId: big.sheetId, rowIndex: 0, columnIndex: 0 }, fields: 'userEnteredValue', rows: [{ values: [text('id'), text('note')] }, ...bigKeys.slice(0, 1005).map(([key]) => ({ values: [text(key)] }))] } },
            { updateCells: { start: { sheetId: big.sheetId, rowIndex: 2007, columnIndex: 0 }, fields: 'userEnteredValue', rows: bigKeys.slice(1005).map(([key]) => ({ values: [text(key)] })) } },
            {
              updateCells: {
                start: { sheetId: small.sheetId, rowIndex: 0, columnIndex: 0 },
                fields: 'userEnteredValue',
                rows: [{ values: [text('id'), text('group'), text('note')] }, { values: [text('a'), text('g1'), text('n')] }, { values: [text('b'), text('g2'), text('n')] }, { values: [text('c'), text('g1'), text('n')] }, { values: [text('d'), {}, text('n')] }],
              },
            },
          ],
        },
      });

      // Big tab: every key with its row number, across three chunks and a blank gap longer than a chunk, ending at the grid edge.
      const positions = await snapshotHeaderKeysAndPositions(sheets, spreadsheetId, big.title, ['id']);
      assert.deepStrictEqual(positions.header, ['id', 'note']);
      assert.strictEqual(positions.keySet.size, bigKeys.length);
      for (const [key, row] of bigKeys) assert.strictEqual(positions.keyToRowMap.get(key), row, `row of ${key}`);

      // Small tab: the duplicate is reported with both rows.
      await assert.rejects(snapshotHeaderKeysAndPositions(sheets, spreadsheetId, small.title, ['group']), (err: Error) => {
        assert.ok(err.message.includes('"g1" (rows 2, 4)'), err.message);
        return true;
      });
      const keyed = await snapshotHeaderAndKeys(sheets, spreadsheetId, small.title, ['id']);
      assert.deepStrictEqual([...keyed.keySet].sort(), ['a', 'b', 'c', 'd']);
      const ensured = await ensureTabAndHeaders(sheets, { spreadsheetId, sheetTitle: small.title, requiredHeader: ['id', 'group', 'note'], keyColumns: ['id'] });
      assert.deepStrictEqual(ensured.header, ['id', 'group', 'note']);
      assert.deepStrictEqual([...ensured.keySet].sort(), ['a', 'b', 'c', 'd']);

      // performBatchUpdates writes to its own tab only; RAW keeps a formula as text and USER_ENTERED evaluates it.
      assert.deepStrictEqual(await performBatchUpdates(sheets, spreadsheetId, small.title, [{ row: ['a', 'g1', '=1+1'], existingRowIndex: 2 }], ['id', 'group', 'note'], 50, 'RAW'), { updatedRows: 1 });
      assert.deepStrictEqual(await performBatchUpdates(sheets, spreadsheetId, small.title, [{ row: ['b', 'g2', '=1+1'], existingRowIndex: 3 }], ['id', 'group', 'note'], 50, 'USER_ENTERED'), { updatedRows: 1 });

      // Google refuses a cell over 50,000 characters, so the append fails and nothing is written.
      const refused = await upsertByKey(sheets, {
        spreadsheetId,
        sheetTitle: small.title,
        rows: [['e', 'g9', 'x'.repeat(50_001)]],
        canonicalHeaders: ['id', 'group', 'note'],
        options: { keyStrategy: { keyColumns: ['id'], useProviderIdLogic: false }, allowUpdates: true },
        logger,
      });
      assert.strictEqual(allWritesFailed(refused), true, JSON.stringify(refused).slice(0, 500));

      // A tab that does not exist: the header read is refused and that is an error, not an empty key set; no tab is created.
      const missing = 'NoSuchTab';
      await assert.rejects(snapshotHeaderKeysAndPositions(sheets, spreadsheetId, missing, ['id']), /Unable to parse range/);
      await assert.rejects(snapshotHeaderAndKeys(sheets, spreadsheetId, missing, ['id']), /Unable to parse range/);
      await assert.rejects(upsertByKey(sheets, { spreadsheetId, sheetTitle: missing, rows: [['b', 'B']], canonicalHeaders: ['id', 'name'], options: { keyStrategy: { keyColumns: ['id'], useProviderIdLogic: false }, allowUpdates: true }, logger }), /Unable to parse range/);

      // One read of the spreadsheet: tab list, both tabs' cells and the default tab.
      const read = await sheets.spreadsheets.get({ spreadsheetId, includeGridData: true, fields: 'sheets(properties(sheetId,title),data.rowData.values.userEnteredValue)' });
      const tabs = read.data.sheets ?? [];
      assert.ok(!tabs.some((s) => s.properties?.title === missing), 'no tab was created for the missing tab');
      const rowsOf = (sheetId: number) => tabs.find((s) => s.properties?.sheetId === sheetId)?.data?.[0]?.rowData ?? [];
      const value = (sheetId: number, row: number, col: number) => rowsOf(sheetId)[row - 1]?.values?.[col]?.userEnteredValue;
      assert.strictEqual(value(small.sheetId, 2, 2)?.stringValue, '=1+1', 'RAW stores the text');
      assert.strictEqual(value(small.sheetId, 3, 2)?.formulaValue, '=1+1', 'USER_ENTERED evaluates it');
      assert.strictEqual(value(small.sheetId, 4, 2)?.stringValue, 'n', 'rows that were not updated keep their cells');
      assert.strictEqual(rowsOf(small.sheetId).length, 5, 'the refused append wrote no row');
      assert.strictEqual(value(big.sheetId, 2, 0)?.stringValue, 'k0', 'the other tab is untouched');
      assert.strictEqual(value(big.sheetId, 3001, 0)?.stringValue, 'b993', 'the other tab is untouched');
      assert.strictEqual(rowsOf(0).length, 0, 'the default tab was not written');
    } finally {
      await deleteTestTabs(spreadsheetId, [big.gid, small.gid]);
    }
  });
});
