import followRedirects from 'follow-redirects';
import type { IncomingMessage } from 'http';
import type { RequestFilteringHttpAgent, RequestFilteringHttpsAgent } from 'request-filtering-agent';
import { PassThrough, pipeline } from 'stream';

const MAX_REDIRECTS = 5;

export type SourceAgents = { http: RequestFilteringHttpAgent; https: RequestFilteringHttpsAgent };

// Keep dynamic import() intact in CJS output so ESM-only request-filtering-agent loads on Node 20.0-20.18.
const importEsm = new Function('specifier', 'return import(specifier)') as <T>(specifier: string) => Promise<T>;

/** Agents that refuse private, loopback, link-local and metadata addresses, whether given as a name, a literal or a redirect target. */
export async function createPublicOnlyAgents(): Promise<SourceAgents> {
  const { RequestFilteringHttpAgent, RequestFilteringHttpsAgent } = await importEsm<typeof import('request-filtering-agent')>('request-filtering-agent');
  return { http: new RequestFilteringHttpAgent(), https: new RequestFilteringHttpsAgent() };
}

export interface HttpSource {
  /** Response body; errors if the connection drops before the body is complete */
  stream: PassThrough;
  headers: IncomingMessage['headers'];
}

// The library's message names the resolved address, which would tell a caller what an internal name points at.
const REFUSED_ADDRESS = /is not allowed\. Because|Connecting to a Unix domain socket is not allowed/;

/** GET a URL, following at most 5 redirects, through the given agents. Callers pass `createPublicOnlyAgents()`; only tests pass anything else. */
export function openHttpSource(url: string, agents: SourceAgents): Promise<HttpSource> {
  return new Promise((resolve, reject) => {
    const client = url.startsWith('https://') ? followRedirects.https : followRedirects.http;
    const request = client.get(url, { maxRedirects: MAX_REDIRECTS, agents }, (response) => {
      if (!response.statusCode || response.statusCode < 200 || response.statusCode >= 300) {
        response.resume();
        reject(new Error(`Failed to fetch file from ${url}: ${response.statusMessage || response.statusCode}`));
        return;
      }
      const stream = new PassThrough();
      // pipeline destroys the output with the error when the connection drops mid-body, so a short body never ends cleanly
      pipeline(response, stream, () => {});
      resolve({ stream, headers: response.headers });
    });
    request.on('error', (error: Error) => {
      reject(REFUSED_ADDRESS.test(error.message) ? new Error(`Failed to fetch file from ${url}: the address is not a public one`) : error);
    });
  });
}
