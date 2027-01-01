import '../lib/env-loader.ts';
import type { ServerConfig } from '@mcp-z/mcp-sheets';
import { setup } from '@mcp-z/mcp-sheets';
import { Client, StreamableHTTPClientTransport } from '@modelcontextprotocol/client';
import assert from 'assert';
import * as fs from 'fs';
import { safeRmSync } from 'fs-remove-compat';
import getPort from 'get-port';
import * as path from 'path';
import { pathToFileURL } from 'url';
import { startAuthorizationServer } from '../lib/authorization-server.ts';

// The real server over real HTTP. Nothing here may reach Google: a request that would leave this machine is recorded and stopped before it is sent.
describe('--auth=authorization-server (sheets)', () => {
  const baseDir = path.resolve('.tmp', `authorization-server-${process.pid}`);
  const originalFetch = globalThis.fetch;
  const stopped: { host: string; authorization: string | null }[] = [];
  let authorizationServer: Awaited<ReturnType<typeof startAuthorizationServer>>;
  let server: Awaited<ReturnType<typeof setup.createHTTPServer>>;
  let base: string;

  function config(port: number, issuer: string): ServerConfig {
    const url = `http://127.0.0.1:${port}`;
    return {
      name: 'test-server',
      version: '0.0.0-test',
      transport: { type: 'http', port },
      baseDir,
      baseUrl: url,
      logLevel: 'silent',
      auth: 'authorization-server',
      authorizationServer: { issuer, resource: `${url}/mcp`, clientId: 'mcp-sheets', clientSecret: 'mcp-sheets-secret' },
      resourceStoreUri: pathToFileURL(path.join(baseDir, 'files')).href,
      repositoryUrl: 'https://github.com/mcp-z/mcp-sheets',
    };
  }

  before(async () => {
    fs.mkdirSync(baseDir, { recursive: true });
    globalThis.fetch = async (input, init) => {
      const request = new Request(input, init);
      const { hostname } = new URL(request.url);
      if (hostname === '127.0.0.1') return originalFetch(request);
      stopped.push({ host: hostname, authorization: request.headers.get('authorization') });
      throw new Error(`the test stopped a request to ${hostname}`);
    };
    authorizationServer = await startAuthorizationServer();
    const port = await getPort({ host: '127.0.0.1' });
    base = `http://127.0.0.1:${port}`;
    server = await setup.createHTTPServer(config(port, authorizationServer.issuer));
  });
  after(async () => {
    await server?.close();
    await authorizationServer?.close();
    globalThis.fetch = originalFetch;
    safeRmSync(baseDir, { recursive: true, force: true });
  });
  beforeEach(() => {
    authorizationServer.exchanges.length = 0;
    stopped.length = 0;
  });

  async function connect(token: string, mode: 'legacy' | { pin: string } = 'legacy'): Promise<Client> {
    const client = new Client({ name: 'authorization-server-test', version: '0.0.0-test' }, { versionNegotiation: { mode } });
    await client.connect(new StreamableHTTPClientTransport(new URL(`${base}/mcp`), { requestInit: { headers: { Authorization: `Bearer ${token}` } } }));
    return client;
  }

  for (const [label, token] of [
    ['no token', () => undefined],
    ['an expired token', () => authorizationServer.issueToken(`${base}/mcp`, { exp: Math.floor(Date.now() / 1000) - 60 })],
    ['a token for another server', () => authorizationServer.issueToken('https://other.example.com/mcp')],
    ['a token from another issuer', () => authorizationServer.issueToken(`${base}/mcp`, { iss: 'https://other.example.com' })],
  ] as const) {
    it(`answers 401 for ${label} and names the metadata address, which answers`, async () => {
      const value = token();
      const response = await fetch(`${base}/mcp`, {
        method: 'POST',
        headers: { 'content-type': 'application/json', accept: 'application/json, text/event-stream', ...(value && { authorization: `Bearer ${value}` }) },
        body: JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' }),
      });
      assert.strictEqual(response.status, 401);
      const challenge = response.headers.get('www-authenticate') ?? '';
      const address = /resource_metadata="([^"]+)"/.exec(challenge)?.[1];
      assert.strictEqual(address, `${base}/.well-known/oauth-protected-resource/mcp`, challenge);

      const metadata = await fetch(address);
      assert.strictEqual(metadata.status, 200);
      assert.strictEqual(metadata.headers.get('access-control-allow-origin'), '*');
      const document = (await metadata.json()) as { resource?: string; authorization_servers?: string[] };
      assert.strictEqual(document.resource, `${base}/mcp`);
      assert.deepStrictEqual(document.authorization_servers, [authorizationServer.issuer]);
      assert.strictEqual(authorizationServer.exchanges.length, 0);
    });
  }

  for (const [label, status, code, headers, body] of [
    ['broken JSON', 400, -32700, {}, '{"private-text'],
    ['a body over 10 MB', 413, -32600, {}, `"private-text${'a'.repeat(11 * 1024 * 1024)}"`],
    ['an unknown compression', 415, -32600, { 'content-encoding': 'zz' }, 'private-text'],
    ['an unknown text encoding', 415, -32600, { 'content-type': 'application/json; charset=zz' }, 'private-text'],
  ] as const) {
    it(`answers ${label} with a short JSON-RPC error, and neither answers nor logs the body`, async () => {
      const logged: unknown[] = [];
      const originalError = console.error;
      console.error = (...args: unknown[]) => void logged.push(...args);
      try {
        const response = await fetch(`${base}/mcp`, { method: 'POST', headers: { 'content-type': 'application/json', ...headers }, body });
        const text = await response.text();
        assert.strictEqual(response.status, status);
        assert.strictEqual(JSON.parse(text).error.code, code);
        assert.ok(!text.includes('private') && !text.includes('node_modules'), text);
        assert.deepStrictEqual(logged, []);
      } finally {
        console.error = originalError;
      }
    });
  }

  for (const [label, mode] of [
    ['a legacy client', 'legacy'],
    ['a 2026-07-28 client', { pin: '2026-07-28' }],
  ] as const) {
    it(`lists tools for ${label} holding a valid token`, async () => {
      const client = await connect(authorizationServer.issueToken(`${base}/mcp`), mode);
      try {
        const { tools } = await client.listTools();
        assert.ok(tools.some((tool) => tool.name === 'spreadsheet-find'));
      } finally {
        await client.close();
      }
    });
  }

  it("exchanges each person's own token and uses the provider token that came back for it", async () => {
    const tokens = [authorizationServer.issueToken(`${base}/mcp`), authorizationServer.issueToken(`${base}/mcp`)];
    for (const token of tokens) {
      const client = await connect(token);
      try {
        // The call ends where the server first uses the provider token: asking Google for the person's address, which the test stops.
        const result = await client.callTool({ name: 'spreadsheet-find', arguments: { spreadsheetRef: 'report' } }).then(
          (value) => JSON.stringify(value),
          (error: Error) => error.message
        );
        assert.ok(result.includes('Google address'), result);
      } finally {
        await client.close();
      }
    }

    const { exchanges } = authorizationServer;
    assert.deepStrictEqual(
      exchanges.map((exchange) => exchange.subjectToken),
      tokens
    );
    assert.notStrictEqual(exchanges[0]?.providerToken, exchanges[1]?.providerToken);
    assert.deepStrictEqual(
      stopped,
      exchanges.map((exchange) => ({ host: 'www.googleapis.com', authorization: `Bearer ${exchange.providerToken}` }))
    );
  });

  it('stops at start-up when the authorization server cannot be reached', async () => {
    const [port, unused] = [await getPort({ host: '127.0.0.1' }), await getPort({ host: '127.0.0.1' })];
    await assert.rejects(setup.createHTTPServer(config(port, `http://127.0.0.1:${unused}`)));
    await assert.rejects(originalFetch(`http://127.0.0.1:${port}/mcp`), 'the server must not be listening');
  });
});
