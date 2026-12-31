import type { EnrichedExtra } from '@mcp-z/oauth-google';
import type { CallToolResult } from '@mcp-z/server';
import pino from 'pino';

/**
 * Typed handler signature for test files
 * Use with tool's Input type: `let handler: TypedHandler<Input>;`
 */
export type TypedHandler<I> = (input: I, extra: EnrichedExtra) => Promise<CallToolResult>;

/**
 * Create EnrichedExtra for testing
 *
 * In production, the middleware automatically creates and injects authContext and logger.
 * In tests, we call handlers directly, so we need to provide it ourselves.
 *
 * Note: The auth and logger here are just placeholders - the real auth/logger come from
 * the middleware wrapper created in create-middleware-context.ts
 */
export function createExtra(transport: 'stdio' | 'http' = 'stdio'): EnrichedExtra {
  return {
    // v2 nests the per-request fields under mcpReq. Only the members handlers actually
    // read are stubbed; the cast avoids restating the SDK's whole context in a fixture.
    mcpReq: {
      id: 'test-request-id',
      method: 'tools/call',
      signal: new AbortController().signal,
      notify: async () => {},
      requestState: () => undefined,
      send: async () => ({}) as unknown,
    },
    // Middleware injects these - placeholders for type compatibility
    authContext: {
      auth: {} as unknown, // Placeholder auth client
      accountId: 'test-account',
    },
    logger: pino({ level: 'silent' }),
    // What the storage middleware layer records for the transport the server runs on
    storageContext: { resourceStoreUri: 'file:///unused', transport: transport === 'stdio' ? { type: 'stdio' } : { type: 'http', port: 1 } },
  } as unknown as EnrichedExtra;
}
