import { fileURLToPath, pathToFileURL } from 'node:url';
import type * as OAuthGoogle from '@mcp-z/oauth-google';
import type * as McpServer from '@mcp-z/server';
import { Module } from 'module';
import { homedir } from 'os';
import * as path from 'path';
import { parseArgs } from 'util';
import type { ServerConfig } from '../types.ts';
import { readPkg } from './version-help.ts';

const pkg = readPkg();
const SERVER_NAME = pkg.name.replace(/^@[^/]+\//, '');

// @mcp-z/oauth-google and @mcp-z/server are requireable at the >=20 floor; deferred so
// --version/--help (handled via version-help.ts, never this file) load neither package.
// `node -e`, `node -p` and stdin scripts define require and __filename as globals, so a typeof check alone
// sends the ESM build down the CJS branch there; only the CJS build has module-scoped bindings that differ from the globals.
const _require = typeof require !== 'undefined' && require !== global.require ? require : Module.createRequire(import.meta.url);

/**
 * Parse Sheets server configuration from CLI arguments and environment.
 *
 * CLI Arguments (all optional):
 * - --auth=<mode>          Authentication mode (default: loopback-oauth)
 *                          Modes: loopback-oauth, service-account, authorization-server
 * - --headless             Disable browser auto-open, return auth URL instead
 * - --redirect-uri=<uri>   OAuth redirect URI (default: ephemeral loopback)
 * - --port=<port>          Enable HTTP transport on specified port
 * - --stdio                Enable stdio transport (default if no port)
 * - --log-level=<level>    Logging level (default: info)
 * - --resource-store-uri=<uri>    Resource store URI for CSV file storage (default: .mcp-z/mcp-sheets/files beside the nearest .mcp.json, else ~/.mcp-z/mcp-sheets/files)
 * - --base-url=<url>       Base URL for HTTP file serving (optional)
 *
 * Environment Variables:
 * - GOOGLE_CLIENT_ID       OAuth client ID (REQUIRED for loopback-oauth / service-account)
 * - GOOGLE_CLIENT_SECRET   OAuth client secret (optional)
 * - AUTH_MODE              Default authentication mode (optional)
 * - HEADLESS               Disable browser auto-open (optional)
 * - TOKEN_STORE_URI        Token storage URI (optional)
 * - PORT                   Default HTTP port (optional)
 * - LOG_LEVEL              Default logging level (optional)
 * - RESOURCE_STORE_URI            Resource store URI (optional, file://)
 * - BASE_URL               Base URL for HTTP file serving (optional)
 *
 * OAuth Scopes (from constants.ts):
 * openid https://www.googleapis.com/auth/userinfo.profile https://www.googleapis.com/auth/userinfo.email https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive
 */
export function parseConfig(args: string[], env: Record<string, string | undefined>): ServerConfig {
  const oauthGoogle = _require('@mcp-z/oauth-google') as typeof OAuthGoogle;
  const mcpServer = _require('@mcp-z/server') as typeof McpServer;

  const transportConfig = mcpServer.parseConfig(args, env);
  const oauthConfig = oauthGoogle.parseConfig(args, env, { type: transportConfig.transport.type, port: transportConfig.transport.port });

  // Parse application-level config (LOG_LEVEL, RESOURCE_STORE_URI, BASE_URL)
  const { values } = parseArgs({
    args,
    options: {
      'log-level': { type: 'string' },
      'base-url': { type: 'string' },
      'resource-store-uri': { type: 'string' },
    },
    strict: false, // Allow other arguments
    allowPositionals: true,
  });

  for (const name of ['log-level', 'resource-store-uri'] as const) {
    const value = values[name];
    // parseArgs gives true for a last argument without a value, and takes a following option as the value.
    if (value !== undefined && (typeof value !== 'string' || value.trim() === '' || value.startsWith('--'))) throw new Error(`--${name} is empty or has no value: give it a value (--${name}=<value>) or remove it`);
  }

  const name = SERVER_NAME;
  // Parse repository URL from package.json, stripping git+ prefix and .git suffix
  const rawRepoUrl = typeof pkg.repository === 'object' ? pkg.repository.url : pkg.repository;
  const repositoryUrl = rawRepoUrl?.replace(/^git\+/, '').replace(/\.git$/, '') ?? `https://github.com/mcp-z/${name}`;
  const baseDir = resolveBaseDir();
  const cliLogLevel = typeof values['log-level'] === 'string' ? values['log-level'] : undefined;
  const envLogLevel = env.LOG_LEVEL || undefined;
  const logLevel = cliLogLevel ?? envLogLevel ?? 'info';

  // Parse storage configuration
  const cliResourceStoreUri = typeof values['resource-store-uri'] === 'string' ? values['resource-store-uri'] : undefined;
  const envResourceStoreUri = env.RESOURCE_STORE_URI || undefined;
  const defaultResourceStorePath = path.join(baseDir, name, 'files');
  const resourceStoreUri = normalizeResourceStoreUri(cliResourceStoreUri ?? envResourceStoreUri ?? defaultResourceStorePath);

  const cliBaseUrl = typeof values['base-url'] === 'string' ? values['base-url'] : undefined;
  const envBaseUrl = env.BASE_URL || undefined;
  const baseUrl = cliBaseUrl ?? envBaseUrl;

  // Combine configs
  return {
    ...oauthConfig, // Includes auth, and either authorizationServer or clientId, headless, redirectUri
    transport: transportConfig.transport,
    logLevel,
    baseDir,
    name,
    version: pkg.version,
    repositoryUrl,
    resourceStoreUri,
    ...(baseUrl && { baseUrl }),
  };
}

function normalizeResourceStoreUri(resourceStoreUri: string): string {
  // A blank path would resolve to the current folder.
  if (resourceStoreUri.trim() === '') throw new Error('--resource-store-uri (RESOURCE_STORE_URI) is blank: give it a value or remove it');
  const filePrefix = 'file://';
  if (resourceStoreUri.startsWith(filePrefix)) {
    const rawPath = resourceStoreUri.slice(filePrefix.length);
    const filePath = rawPath.startsWith('~') ? rawPath.replace(/^~/, homedir()) : rawPath.startsWith('/') ? fileURLToPath(resourceStoreUri) : rawPath;
    return pathToFileURL(path.resolve(filePath)).href;
  }

  if (resourceStoreUri.includes('://')) return resourceStoreUri;

  const expandedPath = resourceStoreUri.startsWith('~') ? resourceStoreUri.replace(/^~/, homedir()) : resourceStoreUri;
  return pathToFileURL(path.resolve(expandedPath)).href;
}

/** The server's data directory: `.mcp-z` beside the nearest .mcp.json (searched from cwd up to home), else in the home directory. */
function resolveBaseDir(): string {
  const mcpServer = _require('@mcp-z/server') as typeof McpServer;
  try {
    const configPath = mcpServer.findConfigPath({ config: '.mcp.json', cwd: process.cwd(), stopDir: homedir() });
    return path.join(path.dirname(configPath), '.mcp-z');
  } catch {
    return path.join(homedir(), '.mcp-z');
  }
}

/**
 * Build production configuration from process globals.
 * Entry point for production server.
 */
export function createConfig(): ServerConfig {
  const mcpServer = _require('@mcp-z/server') as typeof McpServer;
  const envResult = mcpServer.loadServerEnv({ name: SERVER_NAME, baseDir: resolveBaseDir() });
  try {
    return parseConfig(process.argv, process.env);
  } catch (error) {
    throw new Error(`${(error as Error).message}\n${mcpServer.formatServerEnvSearch(envResult)}`);
  }
}
