#!/usr/bin/env bun
/**
 * office-mcp 独立 MCP Client 冒烟（stdio）。
 */
import { resolve } from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const REPO_ROOT = resolve(import.meta.dir, '..');

const transport = new StdioClientTransport({
  command: process.execPath,
  args: ['run', resolve(REPO_ROOT, 'packages/office-mcp/src/server.ts')],
  cwd: REPO_ROOT,
  env: {
    ...process.env,
    OFFICE_MCP_WORKSPACE_ROOT: REPO_ROOT,
  } as Record<string, string>,
});
const client = new Client({ name: 'liri-office-mcp-smoke', version: '1.0.0' });
await client.connect(transport);
try {
  const tools = await client.listTools();
  const resources = await client.listResources();
  const prompts = await client.listPrompts();
  if (tools.tools.length === 0) throw new Error('office-mcp: tools/list 返回空');
  process.stdout.write(
    `${JSON.stringify(
      {
        ok: true,
        server: 'office-mcp',
        tools: tools.tools.map((t) => t.name),
        resources: resources.resources.map((r) => r.uri),
        prompts: prompts.prompts.map((p) => p.name),
      },
      null,
      2
    )}\n`
  );
} finally {
  await client.close();
}
