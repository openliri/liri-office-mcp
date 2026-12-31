import { afterEach, describe, expect, it } from 'bun:test';
import { existsSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { createOfficeMcpServer } from '@openliri/office-mcp/server';
import {
  executeOfficeMcpTool,
  getOfficeMcpToolDefinitions,
  OFFICE_MCP_TOOL_NAMES,
} from '@openliri/office-mcp/tools';
import {
  buildOfficePrompt,
  OFFICE_MCP_PROMPTS,
  OFFICE_MCP_RESOURCES,
  readOfficeResource,
} from '@openliri/office-mcp/content';

const tempDirs: string[] = [];
afterEach(() => {
  for (const dir of tempDirs.splice(0)) {
    rmSync(dir, { recursive: true, force: true });
  }
});

function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'liri-office-mcp-test-'));
  tempDirs.push(dir);
  return dir;
}

function contentText(result: { content?: unknown }): string {
  const first = Array.isArray(result.content) ? result.content[0] : undefined;
  if (first && typeof first === 'object' && 'text' in first) {
    return String((first as { text?: unknown }).text ?? '');
  }
  return '';
}

describe('office-mcp', () => {
  it('exposes all office tools with bounded descriptions and createOfficeMcpServer', () => {
    const defs = getOfficeMcpToolDefinitions();
    expect(defs.map((def) => def.name)).toEqual([...OFFICE_MCP_TOOL_NAMES]);
    for (const def of defs) {
      expect(def.description?.length ?? 0).toBeLessThanOrEqual(800);
      expect(def.inputSchema.type).toBe('object');
    }
    expect(typeof createOfficeMcpServer).toBe('function');
  });

  it('resources and prompts are available', () => {
    expect(OFFICE_MCP_RESOURCES.length).toBeGreaterThan(0);
    expect(OFFICE_MCP_PROMPTS.map((prompt) => prompt.name)).toEqual([
      'office-edit',
      'office-render',
    ]);
    for (const resource of OFFICE_MCP_RESOURCES) {
      expect(readOfficeResource(resource.uri)).toBeTruthy();
    }
    expect(buildOfficePrompt('office-edit', { file_path: 'a.docx' })).toContain(
      'a.docx'
    );
    expect(readOfficeResource('office://missing')).toBeNull();
  });

  it('rejects workspace escape paths', async () => {
    const dir = makeTempDir();
    const result = await executeOfficeMcpTool(
      'file_convert',
      { file_path: join(tmpdir(), 'outside-workspace.docx') },
      { workspaceRoot: dir }
    );
    expect(result.isError).toBe(true);
    const payload = JSON.parse(contentText(result)) as { failureKind?: string };
    expect(payload.failureKind).toBe('workspace_escape');
  });

  it('rejects workspace escape paths in new PDF path params', async () => {
    const dir = makeTempDir();
    for (const args of [
      {
        action: 'image_overlay',
        filepath: 'a.pdf',
        image_path: join(tmpdir(), 'outside-image.png'),
      },
      {
        action: 'insert_pages',
        filepath: 'a.pdf',
        source_filepath: join(tmpdir(), 'outside-source.pdf'),
      },
    ]) {
      const result = await executeOfficeMcpTool('pdf', args, {
        workspaceRoot: dir,
      });
      expect(result.isError).toBe(true);
      const payload = JSON.parse(contentText(result)) as {
        failureKind?: string;
      };
      expect(payload.failureKind).toBe('workspace_escape');
    }
  });

  it('doc_generate writes an artifact inside workspace without base64', async () => {
    const dir = makeTempDir();
    const result = await executeOfficeMcpTool(
      'doc_generate',
      { title: 'MCP Doc ' + Date.now(), content: '# Hello\nMCP', type: 'docx' },
      { workspaceRoot: dir }
    );
    expect(result.isError).not.toBe(true);
    const text = contentText(result);
    const payload = JSON.parse(text) as {
      ok?: boolean;
      data?: { filePath?: string };
    };
    expect(payload.ok).toBe(true);
    expect(payload.data?.filePath).toBeDefined();
    expect(existsSync(payload.data!.filePath!)).toBe(true);
    expect(payload.data!.filePath!.startsWith(dir)).toBe(true);
    expect(text).not.toContain('base64');
  });
});

