import '../../lib/env-loader.ts';
import { mcp, setup } from '@mcp-z/mcp-sheets';
import { composeMiddleware } from '@mcp-z/server';
import assert from 'assert';
import { safeRmSync } from 'fs-remove-compat';
import { resolve } from 'path';
import type { ServerConfig } from '../../../src/types.ts';
import { createExtra } from '../../lib/create-extra.ts';

const env = { GOOGLE_CLIENT_ID: 'test-client-id', GOOGLE_CLIENT_SECRET: 'test-client-secret' };

describe('setup.createDefaultRuntime - exposed without sign-in', () => {
  const baseDir = resolve('.tmp', `runtime-${process.pid}`);
  after(() => safeRmSync(baseDir, { recursive: true, force: true }));

  function httpConfig(args: string[], environment: Record<string, string | undefined> = env): ServerConfig {
    return { ...setup.parseConfig(['--headless', '--port=3999', ...args], environment), baseDir };
  }

  async function startsFor(args: string[], environment: Record<string, string | undefined> = env): Promise<void> {
    const runtime = await setup.createDefaultRuntime(httpConfig(args, environment));
    await runtime.close();
  }

  it('refuses a baseUrl on a host that is not loopback and says to use --auth=authorization-server', async () => {
    await assert.rejects(startsFor(['--base-url=https://mcp.example.com']), /baseUrl names "mcp\.example\.com".*--auth=authorization-server/);
  });

  it('refuses a redirectUri on a host that is not loopback and says to use --auth=authorization-server', async () => {
    await assert.rejects(startsFor(['--redirect-uri=https://mcp.example.com/oauth/callback']), /redirectUri names "mcp\.example\.com".*--auth=authorization-server/);
  });

  it('refuses a public IP address and a private network address', async () => {
    await assert.rejects(startsFor(['--base-url=http://8.8.8.8:3999']), /--auth=authorization-server/);
    await assert.rejects(startsFor(['--base-url=http://192.168.1.20:3999']), /--auth=authorization-server/);
  });

  it('refuses a host that only starts like a loopback one', async () => {
    await assert.rejects(startsFor(['--base-url=http://localhost.example.com']), /--auth=authorization-server/);
    await assert.rejects(startsFor(['--base-url=http://127.0.0.1.example.com']), /--auth=authorization-server/);
  });

  it('starts with no baseUrl or redirectUri', async () => {
    await startsFor([]);
  });

  it('starts on localhost, 127.0.0.0/8 and ::1 without sign-in', async () => {
    for (const host of ['localhost', '127.0.0.1', '127.8.9.10', '[::1]']) {
      await startsFor([`--base-url=http://${host}:3999`]);
      await startsFor([`--redirect-uri=http://${host}:3999/oauth/callback`]);
    }
  });

  it('starts on a public host with --auth=authorization-server', async () => {
    await startsFor(['--auth=authorization-server', '--base-url=https://mcp.example.com', '--authorization-server-url=https://auth.example.com', '--authorization-server-client-id=mcp-sheets'], {
      AUTHORIZATION_SERVER_CLIENT_SECRET: 'test-secret',
    });
  });

  it('does not apply over stdio', async () => {
    const config = { ...setup.parseConfig(['--headless', '--base-url=https://mcp.example.com'], env), baseDir };
    const runtime = await setup.createDefaultRuntime(config);
    await runtime.close();
  });
});

describe('setup.createStorageLayer', () => {
  it('is part of the default middleware, so tools see the transport the server runs on', async () => {
    const baseDir = resolve('.tmp', `runtime-layer-${process.pid}`);
    const config: ServerConfig = { ...setup.parseConfig(['--headless', '--port=3999'], env), baseDir };
    const runtime = await setup.createDefaultRuntime(config);
    try {
      // The first layer is sign-in, which starts a browser flow with no token; the rest are what this checks.
      const layers = runtime.middlewareFactories.slice(1).map((factory) => factory(runtime.deps));
      const probe = { name: 'probe', config: {}, handler: async (_params: unknown, extra: { storageContext?: unknown }) => extra.storageContext };
      const composed = composeMiddleware({ tools: [probe as never], resources: [], prompts: [] }, layers);
      const tool = composed.tools[0];
      assert.ok(tool);
      const seen = await (tool.handler as (params: unknown, extra: unknown) => Promise<{ transport: unknown }>)({}, {});
      assert.deepEqual(seen.transport, config.transport);
    } finally {
      await runtime.close();
      safeRmSync(baseDir, { recursive: true, force: true });
    }
  });

  it('records the transport so csv-get-columns refuses file:// over HTTP and never reaches the disk', async () => {
    const tool = setup.createStorageLayer({ resourceStoreUri: 'file:///unused', transport: { type: 'http', port: 1 } }).withTool?.(mcp.toolFactories.csvGetColumns());
    assert.ok(tool);
    const extra = createExtra('stdio');
    delete (extra as { storageContext?: unknown }).storageContext;
    await assert.rejects((tool.handler as (params: unknown, extra: unknown) => Promise<unknown>)({ sourceUri: 'file:///etc/hosts' }, extra), /file:\/\/ sources are not accepted/);
    assert.deepEqual((extra as unknown as { storageContext: { transport: unknown } }).storageContext.transport, { type: 'http', port: 1 });
  });

  it('treats a tool run without the layer as HTTP', async () => {
    const extra = createExtra('stdio');
    delete (extra as { storageContext?: unknown }).storageContext;
    await assert.rejects(mcp.toolFactories.csvGetColumns().handler({ sourceUri: 'file:///etc/hosts' }, extra), /file:\/\/ sources are not accepted/);
  });
});
