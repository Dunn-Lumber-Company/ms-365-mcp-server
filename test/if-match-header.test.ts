import { readFileSync } from 'node:fs';
import path from 'node:path';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { describe, expect, it, vi } from 'vitest';
import type { GraphClient } from '../src/graph-client.js';
import { registerGraphTools } from '../src/graph-tools.js';

// Against the REAL generated client: update-sharepoint-list-item has no If-Match header in
// the Graph OpenAPI spec, so supportsIfMatch adds one. Lock claims depend on it reaching Graph.
describe('If-Match support, real generated client', () => {
  function setup() {
    const server = new McpServer({ name: 't', version: '1' });
    const calls: Array<[string, { method: string; headers: Record<string, string> }]> = [];
    const graphClient = {
      graphRequest: vi.fn(
        async (p: string, opts: { method: string; headers: Record<string, string> }) => {
          calls.push([p, opts]);
          return { content: [{ type: 'text', text: 'ok' }] };
        }
      ),
    } as unknown as GraphClient;
    const handlers = new Map<string, (p: Record<string, unknown>) => Promise<unknown>>();
    const schemas = new Map<string, Record<string, unknown>>();
    vi.spyOn(server, 'registerTool').mockImplementation(((
      name: string,
      cfg: { inputSchema?: { shape?: Record<string, unknown> } & Record<string, unknown> },
      h: never
    ) => {
      handlers.set(name, h);
      // inputSchema is a ZodObject (or a raw shape); compare on the shape either way
      schemas.set(name, cfg?.inputSchema?.shape ?? cfg?.inputSchema ?? {});
      // eslint-disable-next-line @typescript-eslint/no-explicit-any -- registerTool() has many overloads
    }) as any);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    vi.spyOn(server, 'tool').mockImplementation((() => {}) as any);
    registerGraphTools(server, graphClient, { orgMode: true });
    return { handlers, schemas, calls };
  }

  const ids = { siteId: 's1', listId: 'l1', listItemId: '7' };
  const etag = '"b2a1c3d4-0000-0000-0000-000000000000,3"';

  it('exposes If-Match on update-sharepoint-list-item', () => {
    const { schemas } = setup();
    expect(schemas.get('update-sharepoint-list-item')).toHaveProperty('If-Match');
  });

  it('forwards If-Match as a header on update, and sends none when omitted', async () => {
    const { handlers, calls } = setup();
    const h = handlers.get('update-sharepoint-list-item')!;
    await h({ ...ids, body: { fields: { Status: 'Claimed' } }, 'If-Match': etag });
    expect(calls[0][1].method).toBe('PATCH');
    expect(calls[0][1].headers['If-Match']).toBe(etag);

    await h({ ...ids, body: { fields: { Status: 'Claimed' } } });
    expect(calls[1][1].headers['If-Match']).toBeUndefined();
  });

  it('still forwards the spec-declared If-Match on delete', async () => {
    const { handlers, calls } = setup();
    await handlers.get('delete-sharepoint-list-item')!({ ...ids, 'If-Match': etag });
    expect(calls[0][1].headers['If-Match']).toBe(etag);
  });

  it('does not add If-Match to tools without supportsIfMatch', () => {
    const { schemas } = setup();
    expect(schemas.get('create-sharepoint-list-item')).not.toHaveProperty('If-Match');
    expect(schemas.get('update-mail-message')).not.toHaveProperty('If-Match');
  });
});

// The Dunn allowlist is one exact regex per line; a typo silently hides a tool.
describe('purchasing allowlist', () => {
  const allowlist = readFileSync(
    path.join(__dirname, '..', 'deploy', 'purchasing-tools.txt'),
    'utf8'
  )
    .split('\n')
    .map((l) => l.trim())
    .filter((l) => l && !l.startsWith('#'));
  const endpoints = JSON.parse(
    readFileSync(path.join(__dirname, '..', 'src', 'endpoints.json'), 'utf8')
  ) as Array<{ toolName: string }>;
  const toolNames = new Set(endpoints.map((e) => e.toolName));

  it('names only tools that exist in endpoints.json', () => {
    const missing = allowlist
      .map((l) => l.replace(/^\^/, '').replace(/\$$/, ''))
      .filter((name) => !toolNames.has(name));
    expect(missing).toEqual([]);
  });

  it.each([
    'list-sharepoint-site-lists',
    'list-sharepoint-site-list-items',
    'create-sharepoint-list-item',
    'update-sharepoint-list-item',
    'delete-sharepoint-list-item',
    'list-channel-message-replies',
  ])('includes %s', (name) => {
    expect(allowlist).toContain(`^${name}$`);
  });
});
