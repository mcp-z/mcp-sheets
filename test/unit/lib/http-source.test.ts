import '../../lib/env-loader.ts';
import assert from 'assert';
import { createServer, type Server } from 'http';
import { createPublicOnlyAgents, openHttpSource, type SourceAgents } from '../../../src/lib/http-source.ts';
import { listenOnFreePort } from '../../lib/listen-on-free-port.ts';

async function read(stream: NodeJS.ReadableStream): Promise<string> {
  const chunks: Buffer[] = [];
  for await (const chunk of stream) chunks.push(Buffer.from(chunk as Uint8Array));
  return Buffer.concat(chunks).toString('utf-8');
}

// The filter is lifted for loopback here only, so the first hop of a redirect can be a server on this machine.
// Production passes createPublicOnlyAgents(), which has no allow list and no setting that adds one.
async function allowLoopbackAgents(): Promise<SourceAgents> {
  const { RequestFilteringHttpAgent, RequestFilteringHttpsAgent } = await import('request-filtering-agent');
  const allowIPAddressList = ['127.0.0.1'];
  return { http: new RequestFilteringHttpAgent({ allowIPAddressList }), https: new RequestFilteringHttpsAgent({ allowIPAddressList }) };
}

describe('http-source', () => {
  const servers: Server[] = [];
  const start = async (handler: Parameters<typeof createServer>[1]): Promise<number> => {
    const server = createServer(handler);
    servers.push(server);
    return (await listenOnFreePort(server, '127.0.0.1')).port;
  };

  afterEach(async () => {
    for (const server of servers.splice(0)) {
      server.closeAllConnections();
      await new Promise<void>((done) => server.close(() => done()));
    }
  });

  it('streams a body and exposes its headers', async () => {
    const port = await start((_req, res) => {
      res.setHeader('content-type', 'text/plain');
      res.end('body');
    });
    const source = await openHttpSource(`http://127.0.0.1:${port}/`, await allowLoopbackAgents());
    assert.equal(source.headers['content-type'], 'text/plain');
    assert.equal(await read(source.stream), 'body');
  });

  it('follows a redirect from an allowed first hop', async () => {
    const port = await start((req, res) => {
      if (req.url === '/start') {
        res.statusCode = 302;
        res.setHeader('location', '/final');
        res.end();
      } else res.end('arrived');
    });
    const source = await openHttpSource(`http://127.0.0.1:${port}/start`, await allowLoopbackAgents());
    assert.equal(await read(source.stream), 'arrived');
  });

  it('refuses a redirect from an allowed first hop to a refused address', async () => {
    for (const target of ['http://169.254.169.254/latest/meta-data/', 'http://10.0.0.5/', 'http://[::1]/', 'http://192.168.0.1/']) {
      const port = await start((_req, res) => {
        res.statusCode = 302;
        res.setHeader('location', target);
        res.end();
      });
      await assert.rejects(openHttpSource(`http://127.0.0.1:${port}/`, await allowLoopbackAgents()), /not a public one/, target);
    }
  });

  it('refuses a redirect to loopback when nothing is allowed, and the target gets no request', async () => {
    let targetRequests = 0;
    const targetPort = await start((_req, res) => {
      targetRequests++;
      res.end('internal');
    });
    // A first hop that is itself loopback is refused by the production agents, so the redirect is never reached.
    const firstPort = await start((_req, res) => {
      res.statusCode = 302;
      res.setHeader('location', `http://127.0.0.1:${targetPort}/`);
      res.end();
    });
    await assert.rejects(openHttpSource(`http://127.0.0.1:${firstPort}/`, await createPublicOnlyAgents()), /not a public one/);
    assert.equal(targetRequests, 0);
  });

  it('stops after 5 redirects', async () => {
    const port = await start((req, res) => {
      const hop = Number(req.url?.slice(1) ?? 0);
      res.statusCode = 302;
      res.setHeader('location', `/${hop + 1}`);
      res.end();
    });
    await assert.rejects(openHttpSource(`http://127.0.0.1:${port}/0`, await allowLoopbackAgents()), /Maximum number of redirects/);
  });

  it('follows exactly 5 redirects', async () => {
    const port = await start((req, res) => {
      const hop = Number(req.url?.slice(1) ?? 0);
      if (hop < 5) {
        res.statusCode = 302;
        res.setHeader('location', `/${hop + 1}`);
        res.end();
      } else res.end('done');
    });
    const source = await openHttpSource(`http://127.0.0.1:${port}/0`, await allowLoopbackAgents());
    assert.equal(await read(source.stream), 'done');
  });

  it('fails on a non-success status', async () => {
    const port = await start((_req, res) => {
      res.statusCode = 404;
      res.statusMessage = 'Not Found';
      res.end('gone');
    });
    await assert.rejects(openHttpSource(`http://127.0.0.1:${port}/`, await allowLoopbackAgents()), /Not Found/);
  });

  it('fails the stream when the connection drops before a declared length is received', async () => {
    const port = await start((_req, res) => {
      res.writeHead(200, { 'content-length': '1000' });
      res.write('only a little');
      setTimeout(() => res.socket?.destroy(), 20);
    });
    const source = await openHttpSource(`http://127.0.0.1:${port}/`, await allowLoopbackAgents());
    await assert.rejects(read(source.stream));
  });

  it('fails the stream when a chunked body is cut off', async () => {
    const port = await start((_req, res) => {
      res.writeHead(200);
      res.write('first chunk');
      setTimeout(() => res.socket?.destroy(), 20);
    });
    const source = await openHttpSource(`http://127.0.0.1:${port}/`, await allowLoopbackAgents());
    await assert.rejects(read(source.stream));
  });
});
