/** Streaming CSV parsing utilities for memory-efficient large file processing */

import { createReadStream } from 'fs';
import { stat } from 'fs/promises';
import { resolve } from 'path';
import { Readable } from 'stream';
import type { ReadableStream as NodeReadableStream } from 'stream/web';
import { fileURLToPath } from 'url';
import { createPublicOnlyAgents, openHttpSource } from '../lib/http-source.ts';

/** Where the server's tools run: a caller over HTTP is not the machine's owner, so it gets no local files and no private network. */
export type SourceTransport = 'stdio' | 'http';

/** The transport recorded by the storage middleware; absent means HTTP. */
export function sourceTransport(extra: { storageContext?: { transport?: { type?: string } } }): SourceTransport {
  return extra.storageContext?.transport?.type === 'stdio' ? 'stdio' : 'http';
}

/** Local paths a file:// URI can name: the text as written, then as a standard file URL, then percent-decoded (so %20 and Unicode escapes open). */
function localPathCandidates(csvUri: string): string[] {
  const rawPath = csvUri.slice('file://'.length);
  const candidates = [rawPath];
  try {
    // The standard form: file:///C:/dir/a%20b.txt on Windows, file:///dir/a%20b.txt elsewhere
    // (a # or ? would be cut off as a fragment or query, naming a different file)
    if (!/[#?]/.test(rawPath)) candidates.push(fileURLToPath(csvUri));
  } catch {
    // not a standard file URL (a relative path, or a name with # or ? that a URL cannot carry)
  }
  try {
    const decoded = decodeURIComponent(rawPath);
    if (decoded !== rawPath) candidates.push(decoded);
  } catch {
    // malformed escapes such as a literal "100%": only the text as written applies
  }
  return candidates.map((candidate) => resolve(candidate));
}

/**
 * Get readable stream from CSV URI
 *
 * Over stdio, file:// URIs stream from disk and http(s) URIs from any host (plain fetch).
 * Over HTTP, file:// is refused before the disk is touched and http(s) URIs may only reach public addresses.
 *
 * Memory efficiency: both kinds stream (no temp files). Consume the stream with `pipeline`,
 * not `pipe`, so a connection that drops mid-download fails the read instead of ending it short.
 *
 * @example
 * ```ts
 * const readStream = await getCsvReadStream(csvUri, 'stdio');
 * const parser = readStream.pipe(parse({ columns: true }));
 * for await (const record of parser) {
 *   // Process record
 * }
 * ```
 */
export async function getCsvReadStream(csvUri: string, transport: SourceTransport): Promise<Readable> {
  if (csvUri.startsWith('file://')) {
    if (transport !== 'stdio') throw new Error('file:// sources are not available over HTTP. Use an http(s) link to a public address, or run the server over stdio.');

    let filePath: string | undefined;
    let firstError: unknown;
    for (const candidate of localPathCandidates(csvUri)) {
      try {
        await stat(candidate);
        filePath = candidate;
        break;
      } catch (error) {
        firstError ??= error;
      }
    }
    if (filePath === undefined) throw firstError;
    return createReadStream(filePath, { encoding: 'utf-8' });
  }

  if (csvUri.startsWith('http://') || csvUri.startsWith('https://')) {
    if (transport === 'stdio') return fetchStream(csvUri);
    return (await openHttpSource(csvUri, await createPublicOnlyAgents())).stream;
  }

  throw new Error(`Invalid CSV URI: ${csvUri}. Must start with file://, http://, or https://`);
}

/** Stdio: the caller owns the machine, so any host is reachable through fetch. */
async function fetchStream(csvUri: string): Promise<Readable> {
  const response = await fetch(csvUri);
  if (!response.ok) {
    throw new Error(`Failed to fetch CSV from ${csvUri}: ${response.statusText}`);
  }

  if (!response.body) {
    throw new Error(`No response body from ${csvUri}`);
  }

  return Readable.fromWeb(response.body as unknown as NodeReadableStream<Uint8Array>);
}
