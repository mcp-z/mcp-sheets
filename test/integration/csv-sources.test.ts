import '../lib/env-loader.ts';
import { ProtocolError } from '@mcp-z/server';
import assert from 'assert';
import { promises as fs } from 'fs';
import http, { createServer, type IncomingMessage, type Server, type ServerResponse } from 'http';
import https from 'https';
import { resolve } from 'path';
import { pathToFileURL } from 'url';
import zlib from 'zlib';
import createCsvGetColumns from '../../src/mcp/tools/csv-get-columns.ts';
import createRowsCsvAppend from '../../src/mcp/tools/rows-csv-append.ts';
import createValuesCsvUpdate from '../../src/mcp/tools/values-csv-update.ts';
import { createExtra } from '../lib/create-extra.ts';
import { listenOnFreePort } from '../lib/listen-on-free-port.ts';

// All three CSV tools through their real handlers against real loopback HTTP servers:
// one stands in for the CSV host, one for Google Sheets' API endpoint.

const WAIT_MS = 10_000;
const PLAIN_CSV = 'name,total\nalice,10\nbob,20\n';

function encodeAs(encoding: string, text: string): Buffer {
  const data = Buffer.from(text);
  const one = (name: string, input: Buffer): Buffer => {
    if (name === 'gzip' || name === 'x-gzip') return zlib.gzipSync(input);
    if (name === 'deflate') return zlib.deflateSync(input);
    if (name === 'br') return zlib.brotliCompressSync(input);
    return input;
  };
  return encoding.split(',').reduce<Buffer>((input, name) => one(name.trim(), input), data);
}

async function until(what: string, condition: () => boolean): Promise<void> {
  const deadline = Date.now() + WAIT_MS;
  while (!condition()) {
    if (Date.now() > deadline) throw new Error(`timed out waiting for ${what}`);
    await new Promise((r) => setTimeout(r, 20));
  }
}

class Stuck extends Error {}

async function settle<T>(call: Promise<T>, timeoutMs = WAIT_MS): Promise<{ value: T } | { error: unknown }> {
  let timer: NodeJS.Timeout | undefined;
  const stuck = new Promise<never>((_resolve, reject) => {
    timer = setTimeout(() => reject(new Stuck(`no answer within ${timeoutMs} ms`)), timeoutMs);
  });
  try {
    return { value: await Promise.race([call, stuck]) };
  } catch (error) {
    return { error };
  } finally {
    clearTimeout(timer);
  }
}

function assertToolError(outcome: { value: unknown } | { error: unknown }): Error {
  assert.ok('error' in outcome, 'the tool call must not succeed');
  assert.ok(!(outcome.error instanceof Stuck), `the tool must fail, not wait: ${String(outcome.error)}`);
  assert.ok(outcome.error instanceof ProtocolError, `expected a ProtocolError, got ${String(outcome.error)}`);
  return outcome.error;
}

describe('CSV tool sources and limits (tool level)', () => {
  const servers: Server[] = [];
  let googlePort = 0;
  let sourcePort = 0;
  let sheetsWrites: { appends: number; batchUpdates: number; lastBatchBody: unknown };
  let sourceClosed: number;
  let sourceRequests: Record<string, number>;
  let lastUserAgent: string | undefined;
  let restoreRequest: (() => void) | undefined;

  before(async () => {
    const google = createServer((req: IncomingMessage, res: ServerResponse) => {
      const chunks: Buffer[] = [];
      req.on('data', (chunk: Buffer) => chunks.push(chunk));
      req.on('end', () => {
        const url = req.url ?? '';
        res.setHeader('content-type', 'application/json');
        if (req.method === 'POST' && url.includes(':batchUpdate')) {
          sheetsWrites.batchUpdates++;
          sheetsWrites.lastBatchBody = JSON.parse(Buffer.concat(chunks).toString('utf-8'));
          res.end(
            JSON.stringify({
              totalUpdatedCells: 4,
              totalUpdatedRows: 2,
              totalUpdatedColumns: 2,
              responses: [{ updatedRange: 'Sheet1!A1:B2' }],
            })
          );
        } else if (req.method === 'POST' && url.includes(':append')) {
          sheetsWrites.appends++;
          res.end(JSON.stringify({ updates: { updatedRows: 2 } }));
        } else if (url.includes('/values/')) {
          res.end(JSON.stringify({ values: [['name', 'total']] }));
        } else {
          res.end(
            JSON.stringify({
              spreadsheetId: 'sheet-1',
              properties: { title: 'Test Sheet' },
              spreadsheetUrl: 'https://docs.google.com/spreadsheets/d/sheet-1',
              sheets: [{ properties: { sheetId: 0, title: 'Sheet1' } }],
            })
          );
        }
      });
    });
    servers.push(google);
    googlePort = (await listenOnFreePort(google, '127.0.0.1')).port;

    // Wide row of 10,000 columns (20 KB) so 2,005 rows exceed 20,000,000 cells quickly
    const wideRow = `${'1,'.repeat(9999)}1\n`;
    // Prepared block of 100 cells × 50,000 chars (~5 MB, under MAX_CSV_RECORD_SIZE) so ~108 repeats exceed MAX_STRING_LENGTH quickly
    const longCellRow = `${`${'a'.repeat(50_000)},`.repeat(99)}${'a'.repeat(50_000)}\n`;

    const source = createServer((req, res) => {
      sourceRequests[req.url ?? ''] = (sourceRequests[req.url ?? ''] ?? 0) + 1;
      lastUserAgent = req.headers['user-agent'];
      const finishedSending = () => res.writableFinished;
      res.on('close', () => {
        if (!finishedSending()) sourceClosed++;
      });

      if (req.url === '/ok/data.csv') {
        res.setHeader('content-type', 'text/csv');
        res.end(PLAIN_CSV);
      } else if (req.url === '/drop/data.csv') {
        res.setHeader('content-type', 'text/csv');
        res.setHeader('content-length', '10000');
        res.write('name,total\nalice,10\n');
        setTimeout(() => res.socket?.destroy(), 50);
      } else if (req.url?.startsWith('/encoded/')) {
        const [, , encoding = '', how = 'ok'] = decodeURIComponent(req.url).split('/');
        const compressed = encodeAs(encoding, PLAIN_CSV);
        res.setHeader('content-encoding', encoding);
        res.setHeader('content-type', 'text/csv');
        if (how === 'drop') {
          res.setHeader('content-length', String(compressed.length + 500));
          res.write(compressed);
          setTimeout(() => res.socket?.destroy(), 50);
        } else {
          res.setHeader('content-length', String(compressed.length));
          res.end(compressed);
        }
      } else if (req.url === '/silent/data.csv') {
        // accepts the request and never answers
      } else if (req.url === '/404flood/data.csv') {
        res.statusCode = 404;
        const timer = setInterval(() => res.write(Buffer.alloc(16 * 1024, 97)), 10);
        res.on('close', () => clearInterval(timer));
      } else if (req.url === '/endless/data.csv') {
        res.setHeader('content-type', 'text/csv');
        res.write('name,total\n');
        const timer = setInterval(() => res.write('alice,10\n'.repeat(200)), 10);
        res.on('close', () => clearInterval(timer));
      } else if (req.url === '/endless-cell/data.csv') {
        // One cell with no newline or comma that never ends
        res.setHeader('content-type', 'text/csv');
        const chunk = Buffer.alloc(64 * 1024, 97);
        const pump = () => {
          while (!res.destroyed) {
            if (!res.write(chunk)) {
              res.once('drain', pump);
              return;
            }
          }
        };
        pump();
      } else if (req.url === '/gzip-endless-cell/data.csv') {
        res.setHeader('content-type', 'text/csv');
        res.setHeader('content-encoding', 'gzip');
        const gzip = zlib.createGzip();
        gzip.pipe(res);
        const chunk = Buffer.alloc(64 * 1024, 97);
        const pump = () => {
          while (!res.destroyed && !gzip.destroyed) {
            if (!gzip.write(chunk)) {
              gzip.once('drain', pump);
              return;
            }
          }
        };
        res.on('close', () => gzip.destroy());
        pump();
      } else if (req.url === '/too-many-cells/data.csv' || req.url === '/gzip-too-many-cells/data.csv') {
        const compressed = req.url.startsWith('/gzip-');
        res.setHeader('content-type', 'text/csv');
        if (compressed) res.setHeader('content-encoding', 'gzip');
        const out = compressed ? zlib.createGzip() : res;
        if (compressed) out.pipe(res);
        const pump = () => {
          while (!res.destroyed && !out.destroyed) {
            if (!out.write(wideRow)) {
              out.once('drain', pump);
              return;
            }
          }
        };
        if (compressed) res.on('close', () => out.destroy());
        pump();
      } else if (req.url === '/gzip-too-many-chars/data.csv') {
        res.setHeader('content-type', 'text/csv');
        res.setHeader('content-encoding', 'gzip');
        const gzip = zlib.createGzip();
        gzip.pipe(res);
        const pump = () => {
          while (!res.destroyed && !gzip.destroyed) {
            if (!gzip.write(longCellRow)) {
              gzip.once('drain', pump);
              return;
            }
          }
        };
        res.on('close', () => gzip.destroy());
        pump();
      } else {
        res.statusCode = 404;
        res.end();
      }
    });
    servers.push(source);
    sourcePort = (await listenOnFreePort(source, '127.0.0.1')).port;
  });

  after(async () => {
    for (const server of servers.splice(0)) {
      server.closeAllConnections();
      await new Promise<void>((done) => server.close(() => done()));
    }
  });

  beforeEach(() => {
    sheetsWrites = { appends: 0, batchUpdates: 0, lastBatchBody: undefined };
    sourceClosed = 0;
    sourceRequests = {};
    lastUserAgent = undefined;

    const realRequest = https.request;
    (https as unknown as { request: unknown }).request = (input: unknown, ...rest: unknown[]) => {
      const url = typeof input === 'string' ? new URL(input) : input instanceof URL ? input : undefined;
      if (!url || !url.hostname.endsWith('googleapis.com')) return (realRequest as (...args: unknown[]) => unknown)(input, ...rest);
      const [options, callback] = typeof rest[0] === 'function' ? [{}, rest[0]] : [(rest[0] ?? {}) as Record<string, unknown>, rest[1]];
      const { agent: _agent, protocol: _protocol, port: _port, host: _host, hostname: _hostname, ...kept } = options;
      return http.request(`http://127.0.0.1:${googlePort}${url.pathname}${url.search}`, kept, callback as never);
    };
    restoreRequest = () => {
      (https as unknown as { request: unknown }).request = realRequest;
    };
  });

  afterEach(() => {
    restoreRequest?.();
  });

  function makeExtra(transport: 'stdio' | 'http', signal?: AbortSignal) {
    const extra = createExtra(transport) as unknown as Record<string, unknown>;
    extra.authContext = { auth: { getAccessToken: async () => 'test-token' }, accountId: 'test-account' };
    if (signal) extra.mcpReq = { signal };
    return extra as never;
  }

  function uriFor(path: string): string {
    return path.includes('://') ? path : `http://127.0.0.1:${sourcePort}${path}`;
  }

  function callGetColumns(transport: 'stdio' | 'http', path: string, signal?: AbortSignal) {
    return createCsvGetColumns().handler({ sourceUri: uriFor(path) }, makeExtra(transport, signal));
  }

  function callAppend(transport: 'stdio' | 'http', path: string, signal?: AbortSignal) {
    return createRowsCsvAppend().handler(
      {
        id: 'sheet-1',
        gid: '0',
        sourceUri: uriFor(path),
        sourceHasHeaders: true,
        headerMap: [
          { source: 'name', target: 'name' },
          { source: 'total', target: 'total' },
        ],
      },
      makeExtra(transport, signal)
    );
  }

  function callUpdate(transport: 'stdio' | 'http', path: string, signal?: AbortSignal, sourceHasHeaders = true) {
    return createValuesCsvUpdate().handler(
      {
        id: 'sheet-1',
        gid: '0',
        sourceUri: uriFor(path),
        startRange: 'A1',
        valueInputOption: 'USER_ENTERED',
        sourceHasHeaders,
      },
      makeExtra(transport, signal)
    );
  }

  describe('over HTTP', () => {
    for (const [name, invoke] of [
      ['csv-get-columns', callGetColumns],
      ['rows-csv-append', callAppend],
      ['values-csv-update', callUpdate],
    ] as const) {
      it(`${name} refuses file:// without revealing whether the file exists`, async () => {
        const messages: string[] = [];
        for (const uri of ['file:///etc/hosts', 'file:///nonexistent/x.csv']) {
          const error = assertToolError(await settle(invoke('http', uri)));
          messages.push(error.message);
        }
        assert.match(messages[0] ?? '', /file:\/\/ sources are not accepted/);
        assert.strictEqual(messages[0], messages[1]);
        assert.strictEqual(sheetsWrites.appends, 0);
        assert.strictEqual(sheetsWrites.batchUpdates, 0);
      });

      it(`${name} refuses loopback and private addresses with 0 requests made`, async () => {
        const error = assertToolError(await settle(invoke('http', '/ok/data.csv')));
        assert.match(error.message, /not a public one/);
        assert.strictEqual(sourceRequests['/ok/data.csv'], undefined);
        for (const address of ['10.0.0.5', '169.254.169.254', '[::1]']) {
          const refused = assertToolError(await settle(invoke('http', `http://${address}/data.csv`)));
          assert.match(refused.message, /not a public one/, address);
        }
        assert.strictEqual(sheetsWrites.appends, 0);
        assert.strictEqual(sheetsWrites.batchUpdates, 0);
      });
    }

    it('treats a missing transport as HTTP', async () => {
      const extra = createExtra('http') as unknown as Record<string, unknown>;
      extra.storageContext = {};
      extra.authContext = { auth: { getAccessToken: async () => 'test-token' }, accountId: 'test-account' };
      const error = assertToolError(await settle(createCsvGetColumns().handler({ sourceUri: 'file:///etc/hosts' }, extra as never)));
      assert.match(error.message, /file:\/\/ sources are not accepted/);
    });
  });

  describe('over stdio', () => {
    it('opens a local file:// path in all three CSV tools', async () => {
      const path = resolve('.tmp', `csv-sources-${process.pid}.csv`);
      await fs.mkdir(resolve('.tmp'), { recursive: true });
      await fs.writeFile(path, PLAIN_CSV);
      try {
        const uri = pathToFileURL(path).href;
        const cols = await settle(callGetColumns('stdio', uri));
        assert.ok('value' in cols, String('error' in cols && cols.error));
        assert.deepStrictEqual((cols.value.structuredContent as { result: { columns: string[] } }).result.columns, ['name', 'total']);

        const appended = await settle(callAppend('stdio', uri));
        assert.ok('value' in appended, String('error' in appended && appended.error));
        assert.strictEqual(sheetsWrites.appends, 1);

        const updated = await settle(callUpdate('stdio', uri));
        assert.ok('value' in updated, String('error' in updated && updated.error));
        assert.strictEqual(sheetsWrites.batchUpdates, 1);
      } finally {
        await fs.rm(path, { force: true });
      }
    });

    it('sends a User-Agent header when fetching links', async () => {
      const outcome = await settle(callGetColumns('stdio', '/ok/data.csv'));
      assert.ok('value' in outcome, String('error' in outcome && outcome.error));
      assert.ok(lastUserAgent && lastUserAgent.length > 0, 'User-Agent header must be sent');
    });

    for (const encoding of ['gzip', 'x-gzip', 'deflate', 'br', 'identity']) {
      it(`decodes Content-Encoding ${encoding} in all three CSV tools`, async () => {
        const path = `/encoded/${encodeURIComponent(encoding)}/ok/data.csv`;
        const cols = await settle(callGetColumns('stdio', path));
        assert.ok('value' in cols, String('error' in cols && cols.error));
        assert.deepStrictEqual((cols.value.structuredContent as { result: { columns: string[] } }).result.columns, ['name', 'total']);

        const appended = await settle(callAppend('stdio', path));
        assert.ok('value' in appended, String('error' in appended && appended.error));

        const updated = await settle(callUpdate('stdio', path));
        assert.ok('value' in updated, String('error' in updated && updated.error));
      });
    }

    it('fails on unsupported or chained Content-Encoding before writing', async () => {
      for (const encoding of ['compress', 'gzip, br']) {
        const error = assertToolError(await settle(callUpdate('stdio', `/encoded/${encodeURIComponent(encoding)}/ok/data.csv`)));
        assert.match(error.message, new RegExp(`Content-Encoding "${encoding}"`));
      }
      assert.strictEqual(sheetsWrites.batchUpdates, 0);
    });

    it('fails cleanly when a plain or gzipped link drops mid-download without writing', async () => {
      assertToolError(await settle(callUpdate('stdio', '/drop/data.csv')));
      assertToolError(await settle(callUpdate('stdio', '/encoded/gzip/drop/data.csv')));
      assert.strictEqual(sheetsWrites.batchUpdates, 0);
    });

    it('stops when the caller cancels before the link answers', async () => {
      const controller = new AbortController();
      const pending = settle(callGetColumns('stdio', '/silent/data.csv', controller.signal));
      await until('the link to receive the request', () => sourceRequests['/silent/data.csv'] === 1);
      controller.abort();
      assertToolError(await pending);
      await until('the connection to close', () => sourceClosed === 1);
    });

    it('stops downloading an endless CSV when the caller cancels', async () => {
      const controller = new AbortController();
      const pending = settle(callUpdate('stdio', '/endless/data.csv', controller.signal));
      await until('the link to receive the request', () => sourceRequests['/endless/data.csv'] === 1);
      setTimeout(() => controller.abort(), 50);
      assertToolError(await pending);
      await until('the connection to close', () => sourceClosed === 1);
      assert.strictEqual(sheetsWrites.batchUpdates, 0);
    });

    it('stops downloading an error page that never ends', async () => {
      assertToolError(await settle(callGetColumns('stdio', '/404flood/data.csv')));
      await until('the connection to close', () => sourceClosed === 1);
    });

    it('stops an endless single cell in all three CSV tools (max_record_size)', async () => {
      for (const [name, invoke] of [
        ['csv-get-columns', callGetColumns],
        ['rows-csv-append', callAppend],
        ['values-csv-update', callUpdate],
      ] as const) {
        sourceClosed = 0;
        const error = assertToolError(await settle(invoke('stdio', '/endless-cell/data.csv')));
        assert.match(error.message, /Max Record Size/i, name);
        await until(`${name} to close the connection`, () => sourceClosed === 1);
      }
      assert.strictEqual(sheetsWrites.appends, 0);
      assert.strictEqual(sheetsWrites.batchUpdates, 0);
    });

    it('applies max_record_size to decoded gzip data', async () => {
      const error = assertToolError(await settle(callGetColumns('stdio', '/gzip-endless-cell/data.csv')));
      assert.match(error.message, /Max Record Size/i);
      await until('the compressed connection to close', () => sourceClosed === 1);
    });

    it('stops values-csv-update once a plain or gzipped CSV exceeds 20,000,000 cells without writing', async () => {
      for (const path of ['/too-many-cells/data.csv', '/gzip-too-many-cells/data.csv']) {
        sourceClosed = 0;
        const error = assertToolError(await settle(callUpdate('stdio', path, undefined, false), 30_000));
        assert.match(error.message, /20,000,000 cells/, path);
        await until(`connection to close for ${path}`, () => sourceClosed === 1);
      }
      assert.strictEqual(sheetsWrites.batchUpdates, 0);
    });

    it('stops values-csv-update once a gzipped CSV of long cells exceeds 50,000,000 characters without writing', async () => {
      sourceClosed = 0;
      const error = assertToolError(await settle(callUpdate('stdio', '/gzip-too-many-chars/data.csv', undefined, false), 30_000));
      assert.match(error.message, /maximum update payload size/);
      await until('connection to close for /gzip-too-many-chars/data.csv', () => sourceClosed === 1);
      assert.strictEqual(sheetsWrites.batchUpdates, 0);
    });
  });
});
