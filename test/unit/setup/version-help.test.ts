import assert from 'assert';
import { handleVersionHelp } from '../../../src/setup/version-help.ts';

describe('setup/version-help', () => {
  it('help names the private configuration file location and authorization-server mode (no DCR)', () => {
    const { handled, output } = handleVersionHelp(['--help']);
    assert.strictEqual(handled, true);
    assert.ok(output?.includes('~/.config/mcp-z/mcp-sheets/.env'));
    assert.ok(output?.includes('authorization-server'));
    assert.ok(!output?.includes('--dcr-store-uri'));
    assert.ok(!output?.includes('DCR_STORE_URI'));
  });

  it('help names the full resource store default', () => {
    assert.ok(handleVersionHelp(['--help']).output?.includes('(default: .mcp-z/mcp-sheets/files beside the nearest .mcp.json, else ~/.mcp-z/mcp-sheets/files)'));
  });
});
