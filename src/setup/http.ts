import { composeMiddleware, connectHttp, defaultCacheHints, McpServer, registerPrompts, registerResources, registerTools } from '@mcp-z/server';
import cors from 'cors';
import express, { type NextFunction, type Request, type Response } from 'express';
import { STATUS_CODES } from 'http';
import type { RuntimeOverrides, ServerConfig } from '../types.ts';
import { createDefaultRuntime } from './runtime.ts';

export async function createHTTPServer(config: ServerConfig, overrides?: RuntimeOverrides) {
  const runtime = await createDefaultRuntime(config, overrides);
  const modules = runtime.createDomainModules();
  const layers = runtime.middlewareFactories.map((factory) => factory(runtime.deps));
  const composed = composeMiddleware(modules, layers);
  const logger = runtime.deps.logger;
  const port = config.transport.port;
  if (!port) throw new Error('Port is required for HTTP transport');

  const tools = [...composed.tools, ...runtime.deps.oauthAdapters.accountTools];
  const prompts = [...composed.prompts, ...runtime.deps.oauthAdapters.accountPrompts];

  // Built per request (HTTP) and per connection (stdio), not shared. The SDK caches the
  // negotiated protocol revision on the McpServer instance - its own docs say a negotiated
  // session never re-routes a method onto the other era - so one shared instance pins itself
  // to whichever revision reaches it first and answers the other with -32601.
  const buildServer = () => {
    const mcpServer = new McpServer({ name: config.name, version: config.version }, { cacheHints: defaultCacheHints });
    registerTools(mcpServer, tools);
    registerResources(mcpServer, composed.resources);
    registerPrompts(mcpServer, prompts);
    return mcpServer;
  };

  const app = express();
  app.use(express.json({ limit: '10mb' }));
  // Express's default answer to an unreadable body shows server paths and logs the body. Never use error.message here: it can quote the body.
  app.use((error: { status?: number; type?: string }, _req: Request, res: Response, next: NextFunction) => {
    const { status, type } = error;
    if (res.headersSent || status === undefined || status < 400 || status > 499) return next(error);
    const rpcError = type === 'entity.parse.failed' ? { code: -32700, message: 'Invalid JSON' } : { code: -32600, message: STATUS_CODES[status] ?? 'Invalid request' };
    res.status(status).json({ jsonrpc: '2.0', error: rpcError, id: null });
  });

  if (runtime.deps.oauthAdapters.start) {
    await runtime.deps.oauthAdapters.start();
  }

  // Must mount '/mcp' before any permissive app-level cors(), or that layer answers its
  // preflight first; pass baseUrl's origin/host below or a public deployment 403s itself.
  const publicUrl = config.baseUrl ? new URL(config.baseUrl) : undefined;
  logger.info(`Starting ${config.name} MCP server (http)`);
  const { close, httpServer } = await connectHttp(buildServer, {
    logger,
    app,
    port,
    allowedOrigins: publicUrl ? [publicUrl.origin] : undefined,
    allowedHosts: publicUrl ? [publicUrl.host] : undefined,
    bearerAuth: runtime.deps.oauthAdapters.bearerAuth,
  });

  // The loopback OAuth callback and protected resource metadata endpoints are
  // meant to be reached from a browser on another origin. Keep cors() for them,
  // scoped to their own routes - never in front of '/mcp'.
  if (runtime.deps.oauthAdapters.loopbackRouter) {
    app.use('/', cors(), runtime.deps.oauthAdapters.loopbackRouter);
    logger.info('Mounted loopback OAuth callback router');
  }

  if (runtime.deps.oauthAdapters.protectedResourceMetadata) {
    const { paths, document } = runtime.deps.oauthAdapters.protectedResourceMetadata;
    for (const metadataPath of paths) app.get(metadataPath, cors(), (_req, res) => void res.json(document));
    logger.info('Mounted OAuth protected resource metadata endpoints', { paths });
  }

  logger.info('http transport ready');

  return {
    httpServer,
    logger,
    close: async () => {
      await close();
      await runtime.close();
    },
  };
}
