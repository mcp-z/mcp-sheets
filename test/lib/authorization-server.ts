import { createSign, generateKeyPairSync, randomUUID } from 'crypto';
import { createServer } from 'http';
import { listenOnFreePort } from './listen-on-free-port.ts';

const KEY_ID = 'test-key';
const segment = (value: unknown) => Buffer.from(JSON.stringify(value)).toString('base64url');

export interface ExchangeRequest {
  subjectToken: string;
  providerToken: string;
}

/**
 * A small authorization server on loopback: RFC 8414 metadata, a JWKS, signed JWT access tokens and an RFC 8693 token exchange.
 * `exchanges` records every exchange request with the provider token it was answered with.
 */
export async function startAuthorizationServer() {
  const { privateKey, publicKey } = generateKeyPairSync('rsa', { modulusLength: 2048 });
  const exchanges: ExchangeRequest[] = [];
  let issuer = '';

  const server = createServer((req, res) => {
    const chunks: Buffer[] = [];
    req.on('data', (chunk) => chunks.push(chunk));
    req.on('end', () => {
      res.setHeader('content-type', 'application/json');
      if (req.url === '/.well-known/oauth-authorization-server') return void res.end(JSON.stringify({ issuer, jwks_uri: `${issuer}/jwks`, token_endpoint: `${issuer}/token` }));
      if (req.url === '/jwks') return void res.end(JSON.stringify({ keys: [{ ...publicKey.export({ format: 'jwk' }), kid: KEY_ID, alg: 'RS256', use: 'sig' }] }));
      if (req.url === '/token') {
        const subjectToken = new URLSearchParams(Buffer.concat(chunks).toString('utf8')).get('subject_token') ?? '';
        const providerToken = `provider-token-${randomUUID()}`;
        exchanges.push({ subjectToken, providerToken });
        return void res.end(JSON.stringify({ access_token: providerToken, token_type: 'Bearer', expires_in: 300 }));
      }
      res.statusCode = 404;
      res.end('{}');
    });
  });
  const { port } = await listenOnFreePort(server, '127.0.0.1');
  issuer = `http://127.0.0.1:${port}`;

  /** A signed access token. `claims` replaces the defaults, which are good for `audience` for ten minutes. */
  function issueToken(audience: string, claims: Record<string, unknown> = {}): string {
    const now = Math.floor(Date.now() / 1000);
    const body = `${segment({ alg: 'RS256', typ: 'at+jwt', kid: KEY_ID })}.${segment({ iss: issuer, aud: audience, sub: randomUUID(), client_id: 'test-client', scope: 'openid email', iat: now, exp: now + 600, ...claims })}`;
    return `${body}.${createSign('RSA-SHA256').update(body).sign(privateKey).toString('base64url')}`;
  }

  async function close(): Promise<void> {
    server.closeAllConnections();
    await new Promise<void>((resolve) => server.close(() => resolve()));
  }

  return { issuer, exchanges, issueToken, close };
}
