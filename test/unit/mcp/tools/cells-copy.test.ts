import { sheets as sheetsApi } from '@googleapis/sheets';
import { ProtocolError, ProtocolErrorCode } from '@mcp-z/server';
import assert from 'assert';
import { toolFactories } from '../../../../src/mcp/index.ts';
import { type CellsCopySheets, copyCells, type Input } from '../../../../src/mcp/tools/cells-copy.ts';
import { calculatePasteRange, cellBlockToA1 } from '../../../../src/spreadsheet/range-operations.ts';

// A real Sheets client with no credentials. Every check below fails before the tool's first request; had it made one, it would fail on the missing credentials and not as InvalidParams.
const sheets = sheetsApi({ version: 'v4' }) as unknown as CellsCopySheets;

const base: Input = { id: 'SID', sourceGid: '0', sourceRange: 'A1:C10', destinationGid: '0', destinationRange: 'E1', pasteType: 'PASTE_NORMAL', pasteOrientation: 'NORMAL' };

async function rejects(input: Partial<Input>) {
  await assert.rejects(
    () => copyCells(sheets, { ...base, ...input }),
    (error: unknown) => error instanceof ProtocolError && error.code === ProtocolErrorCode.InvalidParams
  );
}

describe('cells-copy tool', () => {
  const tool = toolFactories.cellsCopy();

  it('registers with strict gids and default paste modes', () => {
    assert.equal(tool.name, 'cells-copy');
    const parsed = tool.config.inputSchema.parse({ id: 'SID', sourceGid: 0, sourceRange: 'A1', destinationGid: '5', destinationRange: 'B2' });
    assert.equal(parsed.sourceGid, '0');
    assert.equal(parsed.destinationGid, '5');
    assert.equal(parsed.pasteType, 'PASTE_NORMAL');
    assert.equal(parsed.pasteOrientation, 'NORMAL');
    for (const gid of [null, undefined, true, -1, 1.5, 'abc', '']) {
      assert.equal(tool.config.inputSchema.safeParse({ ...base, sourceGid: gid }).success, false);
      assert.equal(tool.config.inputSchema.safeParse({ ...base, destinationGid: gid }).success, false);
    }
  });

  it('converts to the JSON Schema that tools/list advertises, accepting integer and digit-string gids', () => {
    // Same call as @modelcontextprotocol/server standardSchemaToJsonSchema(schema, 'input') used by tools/list
    // (node_modules/@modelcontextprotocol/server/dist/mcp-DIH4cS6P.mjs:1685 -> src-Cqbh3MYc.mjs:5377-5381)
    const json = tool.config.inputSchema['~standard'].jsonSchema.input({ target: 'draft-2020-12' }) as { required?: string[]; properties: Record<string, { anyOf?: { type?: string }[] }> };
    assert.ok(json.required?.includes('sourceGid') && json.required.includes('destinationGid'));
    for (const key of ['sourceGid', 'destinationGid']) {
      const types = json.properties[key]?.anyOf?.map((branch) => branch.type).sort();
      assert.deepEqual(types, ['integer', 'string']);
    }
  });

  it('rejects gids above int32', () => {
    for (const gid of [2147483648, '2147483648']) {
      assert.equal(tool.config.inputSchema.safeParse({ ...base, sourceGid: gid }).success, false);
    }
  });

  it('refuses paste types outside the 7 native modes', () => {
    assert.equal(tool.config.inputSchema.safeParse({ ...base, pasteType: 'PASTE_ALL' }).success, false);
    assert.equal(tool.config.inputSchema.safeParse({ ...base, pasteType: 'PASTE_VALUES' }).success, true);
  });

  describe('range validation', () => {
    it('anchors a single destination cell at the source size', () => {
      assert.equal(cellBlockToA1(calculatePasteRange('A1:C10', 'E1', 'NORMAL')), 'E1:G10');
    });

    it('accepts an exact multiple destination and tiles it', () => {
      assert.equal(cellBlockToA1(calculatePasteRange('A1:C10', 'E1:J20', 'NORMAL')), 'E1:J20');
    });

    it('rejects a non-multiple destination before any network call', async () => {
      assert.throws(() => calculatePasteRange('A1:C10', 'E1:H10', 'NORMAL'));
      assert.throws(() => calculatePasteRange('A1:C10', 'E1:G15', 'NORMAL'));
      await rejects({ destinationRange: 'E1:H10' });
      await rejects({ destinationRange: 'E1:G15' });
    });

    it('rejects infinite, reversed, prefixed and invalid ranges before any network call', async () => {
      for (const sourceRange of ['A:B', '1:2', 'C10:A1', 'Main!A1:B2', 'not a range']) await rejects({ sourceRange });
      for (const destinationRange of ['A:B', '1:2', 'E10:E1', 'Main!E1']) await rejects({ destinationRange });
    });

    it('computes the TRANSPOSE footprint', () => {
      assert.equal(cellBlockToA1(calculatePasteRange('A1:C10', 'E1', 'TRANSPOSE')), 'E1:N3');
      // 10x3 transposed is 3x10: a 6x20 destination is a multiple, a 10x3 one is not
      assert.equal(cellBlockToA1(calculatePasteRange('A1:C10', 'E1:X6', 'TRANSPOSE')), 'E1:X6');
      assert.throws(() => calculatePasteRange('A1:C10', 'E1:G10', 'TRANSPOSE'));
    });
  });
});
