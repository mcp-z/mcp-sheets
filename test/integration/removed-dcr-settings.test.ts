import assert from 'assert';
import spawn from 'cross-spawn-cb';
import * as fs from 'fs';
import { safeRmSync } from 'fs-remove-compat';
import * as path from 'path';

// Real server processes: stdin is closed so a server that starts when it should refuse fails the spec instead of hanging it.
describe('removed DCR settings (sheets)', () => {
  const projectDir = path.resolve('.tmp', `removed-dcr-settings-${process.pid}`);
  const serverPath = path.resolve('bin/server.js');
  const baseEnv = () => ({ PATH: process.env.PATH ?? '', GOOGLE_CLIENT_ID: 'test-client-id', LOG_LEVEL: 'error' });

  before(() => {
    fs.mkdirSync(projectDir, { recursive: true });
    fs.writeFileSync(path.join(projectDir, '.mcp.json'), '{ "mcpServers": {} }\n');
  });
  after(() => safeRmSync(projectDir, { recursive: true, force: true }));

  // Resolves with stderr when the server stops with a non-zero exit; fails when it exits cleanly.
  async function refused(args: string[], env: NodeJS.ProcessEnv = {}): Promise<string> {
    try {
      await spawn(process.execPath, [serverPath, ...args], { cwd: projectDir, env: { ...baseEnv(), ...env }, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] });
    } catch (error) {
      return String((error as { stderr?: unknown }).stderr ?? '');
    }
    throw new Error('the server exited cleanly but should have refused to start');
  }

  // stdio where no port is given: the refusal is at config parse, and if it regressed the process exits on closed stdin instead of hanging.
  for (const [label, args, env, token] of [
    ['--auth=dcr', ['--auth=dcr', '--port=39881'], {}, '--auth=dcr'],
    ['AUTH_MODE=dcr', ['--port=39881'], { AUTH_MODE: 'dcr' }, '--auth=dcr'],
    ['--dcr-mode=external', ['--dcr-mode=external'], {}, '--dcr-mode'],
    ['DCR_MODE=external', [], { DCR_MODE: 'external' }, 'DCR_MODE'],
    ['--dcr-store-uri', ['--dcr-store-uri=file:///tmp/dcr.json'], {}, '--dcr-store-uri'],
    ['DCR_STORE_URI', [], { DCR_STORE_URI: 'file:///tmp/dcr.json' }, 'DCR_STORE_URI'],
    ['--dcr-verify-url', ['--dcr-verify-url=http://127.0.0.1:9/verify'], {}, '--dcr-verify-url'],
    ['DCR_VERIFY_URL', [], { DCR_VERIFY_URL: 'http://127.0.0.1:9/verify' }, 'DCR_VERIFY_URL'],
  ] as const) {
    it(`refuses ${label} and points to --auth=authorization-server`, async () => {
      const stderr = await refused([...args], env);
      assert.ok(stderr.includes(token), stderr);
      assert.ok(stderr.includes('--auth=authorization-server'), stderr);
    });
  }
});
