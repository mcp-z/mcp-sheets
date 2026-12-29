import '../../../lib/env-loader.ts';
import { type sheets_v4, sheets as sheetsApi } from '@googleapis/sheets';
import { mcp } from '@mcp-z/mcp-sheets';
import { ProtocolError, ProtocolErrorCode } from '@mcp-z/server';
import assert from 'assert';
import type { Input, Output } from '../../../../src/mcp/tools/cells-copy.ts';
import { createExtra, type TypedHandler } from '../../../lib/create-extra.ts';
import createMiddlewareContext from '../../../lib/create-middleware-context.ts';
import { addTestTabs, deleteTestTabs, sharedSpreadsheet, type TestTab } from '../../../lib/spreadsheet-helpers.ts';

/**
 * Real Google Sheets: every paste type and TRANSPOSE through the tool, then one read of both tabs.
 *
 * Source A1:C2 (2 rows x 3 columns):
 *   A1 = 10 (background)      B1 = =A1*2 (background)   C1 = "text" (borders)
 *   A2 = "Yes" (dropdown)     B2 = 3                    C2 = "x"
 * A conditional format covers A1:C2. Each paste goes to its own destination below the source.
 * PASTE_VALUES goes to the second tab, so a tool that used the source sheet id for the destination would fail.
 * Calls: 1 tabs (both), 1 fill, 2 per paste (read grid, copy) x 8, 1 per rejected paste x 5, 1 read-back, 1 tab removal = 25.
 */

type Cell = sheets_v4.Schema$CellData;
type Pos = { row: number; col: number }; // zero-based

const SOURCE = 'A1:C2';
const SOLID = { style: 'SOLID', color: { red: 0, green: 0, blue: 0 } } as const;
const PINK = { red: 1, green: 0.9, blue: 0.9 };
const GREEN = { red: 0.9, green: 1, blue: 0.9 };
const columnLetter = (col: number) => String.fromCharCode(65 + col);

// Destination top-left cells (zero-based row, column E = 4) and the footprint each paste writes.
const NORMAL_TILED = { row: 0, col: 4, rows: 4, cols: 6, range: 'E1:J4' }; // 2x2 tiles of the 2x3 source
const VALUES = { row: 6, col: 4, rows: 2, cols: 3, range: 'E7' };
const FORMAT = { row: 9, col: 4, rows: 2, cols: 3, range: 'E10' };
const NO_BORDERS = { row: 12, col: 4, rows: 2, cols: 3, range: 'E13' };
const FORMULA = { row: 15, col: 4, rows: 2, cols: 3, range: 'E16' };
const VALIDATION = { row: 18, col: 4, rows: 2, cols: 3, range: 'E19' };
const CONDITIONAL = { row: 21, col: 4, rows: 2, cols: 3, range: 'E22' };
const TRANSPOSED = { row: 24, col: 4, rows: 3, cols: 2, range: 'E25' };
const SOURCE_BLOCK = { row: 0, col: 0, rows: 2, cols: 3 };

describe('cells-copy tool (service-backed tests)', () => {
  let spreadsheetId: string;
  let tab: TestTab;
  let other: TestTab;
  let sheets: sheets_v4.Sheets;
  let handler: TypedHandler<Input>;

  before(async () => {
    const context = await createMiddlewareContext();
    handler = context.middleware.withToolAuth(mcp.toolFactories.cellsCopy()).handler;
    sheets = sheetsApi({ version: 'v4', auth: context.auth });
    spreadsheetId = await sharedSpreadsheet();
    [tab, other] = (await addTestTabs(spreadsheetId, ['cells-copy', 'cells-copy-other'])) as [TestTab, TestTab];
  });

  after(async () => {
    if (tab) await deleteTestTabs(spreadsheetId, other ? [tab.gid, other.gid] : [tab.gid]);
  });

  it('copies each paste type and orientation, rejects bad pastes, and leaves everything else untouched', async () => {
    const sheetId = tab.sheetId;
    const dropdown = { condition: { type: 'ONE_OF_LIST', values: [{ userEnteredValue: 'Yes' }, { userEnteredValue: 'No' }] }, strict: true, showCustomUi: true };

    // One write fills the source and adds the conditional format.
    await sheets.spreadsheets.batchUpdate({
      spreadsheetId,
      requestBody: {
        requests: [
          {
            updateCells: {
              start: { sheetId, rowIndex: 0, columnIndex: 0 },
              fields: 'userEnteredValue,userEnteredFormat,dataValidation',
              rows: [
                {
                  values: [
                    { userEnteredValue: { numberValue: 10 }, userEnteredFormat: { backgroundColor: PINK } },
                    { userEnteredValue: { formulaValue: '=A1*2' }, userEnteredFormat: { backgroundColor: GREEN } },
                    { userEnteredValue: { stringValue: 'text' }, userEnteredFormat: { borders: { top: SOLID, bottom: SOLID, left: SOLID, right: SOLID } } },
                  ],
                },
                { values: [{ userEnteredValue: { stringValue: 'Yes' }, dataValidation: dropdown }, { userEnteredValue: { numberValue: 3 } }, { userEnteredValue: { stringValue: 'x' } }] },
              ],
            },
          },
          {
            addConditionalFormatRule: {
              index: 0,
              rule: {
                ranges: [{ sheetId, startRowIndex: 0, endRowIndex: 2, startColumnIndex: 0, endColumnIndex: 3 }],
                booleanRule: { condition: { type: 'NUMBER_GREATER', values: [{ userEnteredValue: '5' }] }, format: { backgroundColor: { red: 0.6, green: 0.8, blue: 1 } } },
              },
            },
          },
        ],
      },
    });

    const paste = async (overrides: Partial<Input>): Promise<Extract<Output, { type: 'success' }>> => {
      const response = await handler({ id: spreadsheetId, sourceGid: tab.gid, sourceRange: SOURCE, destinationGid: tab.gid, destinationRange: 'E1', pasteType: 'PASTE_NORMAL', pasteOrientation: 'NORMAL', ...overrides }, createExtra());
      const result = (response.structuredContent as { result: Output }).result;
      if (result.type !== 'success') assert.fail('Expected authenticated success');
      return result;
    };

    // PASTE_NORMAL into an exact-multiple destination tiles the source twice across and twice down.
    const normal = await paste({ destinationRange: 'E1:J4' });
    assert.equal(normal.pastedRange, NORMAL_TILED.range);
    assert.equal(normal.destinationSheetTitle, tab.title);
    assert.equal(normal.sheetUrl, `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit#gid=${tab.gid}`);
    // PASTE_VALUES goes to the other tab.
    const values = await paste({ destinationGid: other.gid, destinationRange: VALUES.range, pasteType: 'PASTE_VALUES' });
    assert.equal(values.pastedRange, 'E7:G8');
    assert.equal(values.destinationGid, other.gid);
    assert.equal(values.destinationSheetTitle, other.title);
    assert.equal(values.sourceSheetTitle, tab.title);
    assert.equal(values.sheetUrl, `https://docs.google.com/spreadsheets/d/${spreadsheetId}/edit#gid=${other.gid}`);
    for (const [name, destination, type] of [
      ['format', FORMAT, 'PASTE_FORMAT'],
      ['no borders', NO_BORDERS, 'PASTE_NO_BORDERS'],
      ['formula', FORMULA, 'PASTE_FORMULA'],
      ['data validation', VALIDATION, 'PASTE_DATA_VALIDATION'],
      ['conditional formatting', CONDITIONAL, 'PASTE_CONDITIONAL_FORMATTING'],
    ] as const) {
      const result = await paste({ destinationRange: destination.range, pasteType: type });
      assert.equal(result.pasteType, type, name);
      assert.equal(result.pastedRange, `${columnLetter(destination.col)}${destination.row + 1}:${columnLetter(destination.col + destination.cols - 1)}${destination.row + destination.rows}`, name);
    }
    const transposed = await paste({ destinationRange: TRANSPOSED.range, pasteOrientation: 'TRANSPOSE' });
    assert.equal(transposed.pastedRange, 'E25:F27');

    // Rejected: the transposed 3 x 2 footprint passes the bottom of the 1000-row grid even though the untransposed 2 x 3 block would fit;
    // the source runs past the bottom of the grid; the destination sheet does not exist; the source sheet does not exist; the 3-column source at Y1 runs past the last column (Z).
    const invalidParams = (error: unknown) => error instanceof ProtocolError && error.code === ProtocolErrorCode.InvalidParams;
    await assert.rejects(handler({ id: spreadsheetId, sourceGid: tab.gid, sourceRange: SOURCE, destinationGid: tab.gid, destinationRange: 'A999', pasteType: 'PASTE_NORMAL', pasteOrientation: 'TRANSPOSE' }, createExtra()), invalidParams);
    await assert.rejects(handler({ id: spreadsheetId, sourceGid: tab.gid, sourceRange: 'A999:C1001', destinationGid: tab.gid, destinationRange: 'E30', pasteType: 'PASTE_NORMAL', pasteOrientation: 'NORMAL' }, createExtra()), invalidParams);
    await assert.rejects(handler({ id: spreadsheetId, sourceGid: tab.gid, sourceRange: SOURCE, destinationGid: '2147483646', destinationRange: 'E30', pasteType: 'PASTE_NORMAL', pasteOrientation: 'NORMAL' }, createExtra()), invalidParams);

    await assert.rejects(handler({ id: spreadsheetId, sourceGid: '2147483646', sourceRange: SOURCE, destinationGid: tab.gid, destinationRange: 'E30', pasteType: 'PASTE_NORMAL', pasteOrientation: 'NORMAL' }, createExtra()), invalidParams);

    await assert.rejects(handler({ id: spreadsheetId, sourceGid: tab.gid, sourceRange: SOURCE, destinationGid: tab.gid, destinationRange: 'Y1', pasteType: 'PASTE_NORMAL', pasteOrientation: 'NORMAL' }, createExtra()), invalidParams);

    // One read of the whole area: cell contents, formats, validation and the sheet's conditional formats.
    const read = await sheets.spreadsheets.get({
      spreadsheetId,
      ranges: [tab.a1('A1:Z1000'), other.a1('A1:Z1000')],
      includeGridData: true,
      fields: 'sheets(properties.sheetId,conditionalFormats,data.rowData.values(userEnteredValue,userEnteredFormat,dataValidation))',
    });
    const sheetOf = (id: number) => read.data.sheets?.find((s) => s.properties?.sheetId === id);
    const sheet = sheetOf(tab.sheetId);
    const rowData = sheet?.data?.[0]?.rowData ?? [];
    const otherRows = sheetOf(other.sheetId)?.data?.[0]?.rowData ?? [];
    const cell = (row: number, col: number, rows = rowData): Cell => rows[row]?.values?.[col] ?? {};
    const at = (origin: Pos, row: number, col: number, rows = rowData): Cell => cell(origin.row + row, origin.col + col, rows);
    const hasBorders = (c: Cell) => c.userEnteredFormat?.borders?.top?.style === 'SOLID' && c.userEnteredFormat?.borders?.bottom?.style === 'SOLID' && c.userEnteredFormat?.borders?.left?.style === 'SOLID' && c.userEnteredFormat?.borders?.right?.style === 'SOLID';
    const hasBackground = (c: Cell, color: { red: number; green: number; blue: number }) => {
      const background = c.userEnteredFormat?.backgroundColor;
      return !!background && Math.abs((background.red ?? 0) - color.red) < 0.01 && Math.abs((background.green ?? 0) - color.green) < 0.01 && Math.abs((background.blue ?? 0) - color.blue) < 0.01;
    };
    const hasDropdown = (c: Cell) => c.dataValidation?.condition?.type === 'ONE_OF_LIST';
    const empty = (c: Cell, what: string) => assert.deepEqual(c, {}, what);

    // The source itself is unchanged.
    assert.equal(at(SOURCE_BLOCK, 0, 0).userEnteredValue?.numberValue, 10);
    assert.equal(at(SOURCE_BLOCK, 0, 1).userEnteredValue?.formulaValue, '=A1*2');
    assert.ok(hasBorders(at(SOURCE_BLOCK, 0, 2)));
    assert.ok(hasDropdown(at(SOURCE_BLOCK, 1, 0)));

    // PASTE_NORMAL: values, formulas (relative references move with each tile), formats and borders; four tiles.
    for (const [tileRow, tileCol] of [
      [0, 0],
      [0, 3],
      [2, 0],
      [2, 3],
    ] as const) {
      const origin = { row: NORMAL_TILED.row + tileRow, col: NORMAL_TILED.col + tileCol };
      const where = `tile at ${columnLetter(origin.col)}${origin.row + 1}`;
      assert.equal(at(origin, 0, 0).userEnteredValue?.numberValue, 10, where);
      assert.equal(at(origin, 0, 1).userEnteredValue?.formulaValue, `=${columnLetter(origin.col)}${origin.row + 1}*2`, where);
      assert.equal(at(origin, 0, 2).userEnteredValue?.stringValue, 'text', where);
      assert.equal(at(origin, 1, 0).userEnteredValue?.stringValue, 'Yes', where);
      assert.equal(at(origin, 1, 1).userEnteredValue?.numberValue, 3, where);
      assert.ok(hasBackground(at(origin, 0, 0), PINK) && hasBackground(at(origin, 0, 1), GREEN), `${where} keeps the background`);
      assert.ok(hasBorders(at(origin, 0, 2)), `${where} keeps the borders`);
    }

    // PASTE_VALUES (on the other tab): the computed value of the formula, no formula, no format, no validation.
    assert.equal(at(VALUES, 0, 0, otherRows).userEnteredValue?.numberValue, 10);
    assert.equal(at(VALUES, 0, 1, otherRows).userEnteredValue?.numberValue, 20);
    assert.equal(at(VALUES, 0, 1, otherRows).userEnteredValue?.formulaValue, undefined);
    assert.equal(at(VALUES, 0, 2, otherRows).userEnteredValue?.stringValue, 'text');
    assert.equal(at(VALUES, 1, 0, otherRows).userEnteredValue?.stringValue, 'Yes');
    for (const [row, col] of [
      [0, 0],
      [0, 1],
      [0, 2],
      [1, 0],
      [1, 1],
      [1, 2],
    ] as const) {
      assert.equal(at(VALUES, row, col, otherRows).userEnteredFormat, undefined, 'PASTE_VALUES copies no format');
      assert.equal(at(VALUES, row, col, otherRows).dataValidation, undefined, 'PASTE_VALUES copies no validation');
    }

    // PASTE_FORMAT: backgrounds and borders, no values, no validation.
    assert.ok(hasBackground(at(FORMAT, 0, 0), PINK) && hasBackground(at(FORMAT, 0, 1), GREEN));
    assert.ok(hasBorders(at(FORMAT, 0, 2)));
    for (const [row, col] of [
      [0, 0],
      [0, 1],
      [0, 2],
      [1, 0],
      [1, 1],
      [1, 2],
    ] as const) {
      assert.equal(at(FORMAT, row, col).userEnteredValue, undefined, 'PASTE_FORMAT copies no value');
      assert.equal(at(FORMAT, row, col).dataValidation, undefined, 'PASTE_FORMAT copies no validation');
    }

    // PASTE_NO_BORDERS: values, formula and backgrounds, but no borders.
    assert.equal(at(NO_BORDERS, 0, 0).userEnteredValue?.numberValue, 10);
    assert.equal(at(NO_BORDERS, 0, 1).userEnteredValue?.formulaValue, `=${columnLetter(NO_BORDERS.col)}${NO_BORDERS.row + 1}*2`);
    assert.equal(at(NO_BORDERS, 0, 2).userEnteredValue?.stringValue, 'text');
    assert.ok(hasBackground(at(NO_BORDERS, 0, 0), PINK) && hasBackground(at(NO_BORDERS, 0, 1), GREEN));
    assert.equal(at(NO_BORDERS, 0, 2).userEnteredFormat?.borders, undefined, 'PASTE_NO_BORDERS drops the borders');

    // PASTE_FORMULA: the formula, relative to its new place, and no format or validation.
    assert.equal(at(FORMULA, 0, 1).userEnteredValue?.formulaValue, `=${columnLetter(FORMULA.col)}${FORMULA.row + 1}*2`);
    for (const [row, col] of [
      [0, 0],
      [0, 1],
      [0, 2],
      [1, 0],
      [1, 1],
      [1, 2],
    ] as const) {
      assert.equal(at(FORMULA, row, col).userEnteredFormat, undefined, 'PASTE_FORMULA copies no format');
      assert.equal(at(FORMULA, row, col).dataValidation, undefined, 'PASTE_FORMULA copies no validation');
    }

    // PASTE_DATA_VALIDATION: the dropdown only.
    assert.ok(hasDropdown(at(VALIDATION, 1, 0)));
    for (const [row, col] of [
      [0, 0],
      [0, 1],
      [0, 2],
      [1, 0],
      [1, 1],
      [1, 2],
    ] as const) {
      assert.equal(at(VALIDATION, row, col).userEnteredValue, undefined, 'PASTE_DATA_VALIDATION copies no value');
      assert.equal(at(VALIDATION, row, col).userEnteredFormat, undefined, 'PASTE_DATA_VALIDATION copies no format');
    }
    assert.equal(at(VALIDATION, 0, 0).dataValidation, undefined);

    // PASTE_CONDITIONAL_FORMATTING: a rule now covers the destination; no value, format or validation.
    const covers = (range: sheets_v4.Schema$GridRange | undefined, target: { row: number; col: number; rows: number; cols: number }) =>
      !!range && range.sheetId === tab.sheetId && (range.startRowIndex ?? 0) <= target.row && (range.endRowIndex ?? 0) >= target.row + target.rows && (range.startColumnIndex ?? 0) <= target.col && (range.endColumnIndex ?? 0) >= target.col + target.cols;
    const rules = sheet?.conditionalFormats ?? [];
    assert.ok(
      rules.some((rule) => rule.ranges?.some((range) => covers(range, CONDITIONAL))),
      `a conditional format covers ${CONDITIONAL.range}: ${JSON.stringify(rules.map((rule) => rule.ranges))}`
    );
    for (const [row, col] of [
      [0, 0],
      [0, 1],
      [0, 2],
      [1, 0],
      [1, 1],
      [1, 2],
    ] as const) {
      empty(at(CONDITIONAL, row, col), 'PASTE_CONDITIONAL_FORMATTING writes no cell contents');
    }

    // TRANSPOSE: rows become columns. Source (r, c) lands at destination (c, r).
    assert.equal(at(TRANSPOSED, 0, 0).userEnteredValue?.numberValue, 10);
    assert.ok(at(TRANSPOSED, 1, 0).userEnteredValue?.formulaValue, 'the formula moved to the second row of the first column');
    assert.equal(at(TRANSPOSED, 2, 0).userEnteredValue?.stringValue, 'text');
    assert.ok(hasBorders(at(TRANSPOSED, 2, 0)));
    assert.equal(at(TRANSPOSED, 0, 1).userEnteredValue?.stringValue, 'Yes');
    assert.equal(at(TRANSPOSED, 1, 1).userEnteredValue?.numberValue, 3);
    assert.equal(at(TRANSPOSED, 2, 1).userEnteredValue?.stringValue, 'x');

    // Nothing outside the source and the destinations changed, so the rejected pastes wrote nothing.
    const written = [SOURCE_BLOCK, NORMAL_TILED, FORMAT, NO_BORDERS, FORMULA, VALIDATION, CONDITIONAL, TRANSPOSED];
    for (let row = 0; row < 1000; row++) {
      for (let col = 0; col < 26; col++) {
        if (written.some((block) => row >= block.row && row < block.row + block.rows && col >= block.col && col < block.col + block.cols)) continue;
        empty(cell(row, col), `${columnLetter(col)}${row + 1} is outside every written block`);
      }
    }
    // The other tab holds only the PASTE_VALUES block.
    for (let row = 0; row < 1000; row++) {
      for (let col = 0; col < 26; col++) {
        if (row >= VALUES.row && row < VALUES.row + VALUES.rows && col >= VALUES.col && col < VALUES.col + VALUES.cols) continue;
        empty(cell(row, col, otherRows), `${columnLetter(col)}${row + 1} on the other tab is outside the pasted block`);
      }
    }
  });
});
