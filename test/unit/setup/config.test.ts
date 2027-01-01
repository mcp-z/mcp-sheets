import '../../lib/env-loader.ts';
import type { ServerConfig } from '@mcp-z/mcp-sheets';
import { setup } from '@mcp-z/mcp-sheets';
import assert from 'assert';
import { readFileSync } from 'fs';
import * as path from 'path';
import { pathToFileURL } from 'url';

type LocalServerConfig = Extract<ServerConfig, { auth: 'loopback-oauth' | 'service-account' }>;
const local = (config: ServerConfig): LocalServerConfig => {
  assert.notStrictEqual(config.auth, 'authorization-server');
  return config as LocalServerConfig;
};

describe('setup.parseConfig', () => {
  it('defaults to stdio transport with no args or env', () => {
    const config = setup.parseConfig([], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
    });

    assert.strictEqual(config.transport.type, 'stdio');
  });

  it('defaults headless to true for tests', () => {
    const config = local(
      setup.parseConfig([], {
        GOOGLE_CLIENT_ID: 'test-client-id',
        GOOGLE_CLIENT_SECRET: 'test-client-secret',
        HEADLESS: 'true', // Explicit HEADLESS env var (no NODE_ENV magic)
      })
    );

    assert.strictEqual(config.headless, true);
  });

  it('uses --headless CLI arg to override env var', () => {
    const config = local(
      setup.parseConfig(['--headless'], {
        GOOGLE_CLIENT_ID: 'test-client-id',
        GOOGLE_CLIENT_SECRET: 'test-client-secret',
        HEADLESS: 'false', // Env says false, but CLI arg overrides
      })
    );

    // CLI arg --headless should override HEADLESS env var
    assert.strictEqual(config.headless, true);
  });

  it('parses config from env object parameter', () => {
    const testEnv = {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
    };

    const config = local(setup.parseConfig([], testEnv));

    assert.strictEqual(config.clientId, 'test-client-id');
    assert.strictEqual(config.clientSecret, 'test-client-secret');
  });

  it('uses empty array for args when no CLI arguments provided', () => {
    const config = setup.parseConfig([], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
    });

    // Should parse successfully without CLI args
    assert.strictEqual(config.transport.type, 'stdio');
  });

  it('parses HTTP port from CLI --port flag', () => {
    const config = local(
      setup.parseConfig(['--port=4000'], {
        GOOGLE_CLIENT_ID: 'test-client-id',
        GOOGLE_CLIENT_SECRET: 'test-client-secret',
      })
    );

    assert.strictEqual(config.transport.type, 'http');
    assert.strictEqual(config.transport.port, 4000);
    // redirectUri is only set when explicitly provided via --redirect-uri
    assert.strictEqual(config.redirectUri, undefined);
  });

  it('parses HTTP port from PORT env var', () => {
    const config = local(
      setup.parseConfig([], {
        PORT: '4000',
        GOOGLE_CLIENT_ID: 'test-client-id',
        GOOGLE_CLIENT_SECRET: 'test-client-secret',
      })
    );

    assert.strictEqual(config.transport.type, 'http');
    assert.strictEqual(config.transport.port, 4000);
    // redirectUri is only set when explicitly provided via --redirect-uri
    assert.strictEqual(config.redirectUri, undefined);
  });

  it('CLI --port flag overrides PORT env var', () => {
    const config = local(
      setup.parseConfig(['--port=5000'], {
        PORT: '4000',
        GOOGLE_CLIENT_ID: 'test-client-id',
        GOOGLE_CLIENT_SECRET: 'test-client-secret',
      })
    );

    assert.strictEqual(config.transport.type, 'http');
    assert.strictEqual(config.transport.port, 5000); // CLI flag wins
    // redirectUri is only set when explicitly provided via --redirect-uri
    assert.strictEqual(config.redirectUri, undefined);
  });

  it('parses --redirect-uri when explicitly provided over HTTP', () => {
    const config = local(
      setup.parseConfig(['--port=4000', '--redirect-uri=https://example.com/callback'], {
        GOOGLE_CLIENT_ID: 'test-client-id',
        GOOGLE_CLIENT_SECRET: 'test-client-secret',
      })
    );

    assert.strictEqual(config.redirectUri, 'https://example.com/callback');
  });

  it('parses --auth=authorization-server without GOOGLE_CLIENT_ID', () => {
    const config = setup.parseConfig(['--port=4000', '--base-url=https://mcp.example.com', '--auth=authorization-server', '--authorization-server-url=https://auth.example.com', '--authorization-server-client-id=mcp-sheets'], { AUTHORIZATION_SERVER_CLIENT_SECRET: 'test-secret' });

    assert.strictEqual(config.auth, 'authorization-server');
    assert.ok(config.auth === 'authorization-server');
    assert.strictEqual(config.authorizationServer.issuer, 'https://auth.example.com');
    assert.strictEqual(config.authorizationServer.resource, 'https://mcp.example.com/mcp');
    assert.strictEqual(config.authorizationServer.clientId, 'mcp-sheets');
  });

  it('parses --stdio explicitly', () => {
    const config = setup.parseConfig(['--stdio'], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
    });

    assert.strictEqual(config.transport.type, 'stdio');
  });

  it('defaults to loopback-oauth auth mode', () => {
    const config = setup.parseConfig([], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
    });

    assert.strictEqual(config.auth, 'loopback-oauth');
  });

  it('defaults to loopback-oauth auth mode', () => {
    const config = setup.parseConfig([], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
    });

    assert.strictEqual(config.auth, 'loopback-oauth');
  });

  it('parses --auth=loopback-oauth', () => {
    const config = setup.parseConfig(['--auth=loopback-oauth'], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
    });

    assert.strictEqual(config.auth, 'loopback-oauth');
  });

  it('defaults logLevel to info', () => {
    const config = setup.parseConfig([], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
    });

    assert.strictEqual(config.logLevel, 'info');
  });

  it('refuses an argument without a value', () => {
    for (const name of ['log-level', 'resource-store-uri', 'base-url']) {
      for (const args of [[`--${name}=`], [`--${name}`], [`--${name}`, '--headless']]) assert.throws(() => setup.parseConfig(args, { GOOGLE_CLIENT_ID: 'x' }), new RegExp(`--${name} is empty or has no value`));
    }
  });

  it('takes empty environment variables as not set', () => {
    const env = { GOOGLE_CLIENT_ID: 'x' };
    assert.deepStrictEqual(setup.parseConfig(['--port=3000'], { ...env, LOG_LEVEL: '', RESOURCE_STORE_URI: '', BASE_URL: '' }), setup.parseConfig(['--port=3000'], env));
  });

  it('parses LOG_LEVEL from env', () => {
    const config = setup.parseConfig([], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
      LOG_LEVEL: 'debug',
    });

    assert.strictEqual(config.logLevel, 'debug');
  });

  it('parses --log-level from CLI', () => {
    const config = setup.parseConfig(['--log-level=error'], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
    });

    assert.strictEqual(config.logLevel, 'error');
  });

  it('CLI --log-level overrides LOG_LEVEL env var', () => {
    const config = setup.parseConfig(['--log-level=warn'], {
      GOOGLE_CLIENT_ID: 'test-client-id',
      GOOGLE_CLIENT_SECRET: 'test-client-secret',
      LOG_LEVEL: 'debug',
    });

    assert.strictEqual(config.logLevel, 'warn');
  });
});

describe('server.json resource store entries', () => {
  type Entry = { name: string; value?: unknown; default?: unknown; placeholder?: string };
  const manifest = JSON.parse(readFileSync(path.resolve('server.json'), 'utf8')) as { packages: Array<{ environmentVariables?: Entry[]; packageArguments?: Entry[] }> };
  const entries = manifest.packages.flatMap((pkg) => [...(pkg.environmentVariables ?? []), ...(pkg.packageArguments ?? [])]).filter((entry) => entry.name === 'RESOURCE_STORE_URI' || entry.name === '--resource-store-uri');

  it('has both entries for both transports', () => {
    assert.strictEqual(entries.length, 4);
  });

  it('carries no fixed value or default, so generated configurations do not pin the folder', () => {
    for (const entry of entries) {
      assert.ok(!('value' in entry), `${entry.name} has a value`);
      assert.ok(!('default' in entry), `${entry.name} has a default`);
    }
  });

  it('shows the home form of the default and the parsed default is the folder it describes', () => {
    const config = setup.parseConfig([], { GOOGLE_CLIENT_ID: 'test-client-id' });
    const variables = entries.filter((entry) => entry.name === 'RESOURCE_STORE_URI');
    assert.strictEqual(variables.length, 2);
    for (const entry of variables) assert.strictEqual(entry.placeholder, `file://~/.mcp-z/${config.name}/files`);
    assert.strictEqual(config.resourceStoreUri, pathToFileURL(path.join(config.baseDir, config.name, 'files')).href);
  });
});
