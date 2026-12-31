import { afterEach, describe, expect, it } from 'bun:test';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

import { createMediaMcpServer } from '@openliri/media-mcp/server';
import {
  executeMediaMcpTool,
  getMediaMcpToolDefinitions,
  MEDIA_MCP_DOMAINS,
} from '@openliri/media-mcp/tools';
import {
  buildMediaPrompt,
  MEDIA_MCP_PROMPTS,
  MEDIA_MCP_RESOURCES,
  readMediaResource,
} from '@openliri/media-mcp/content';

const tempDirs: string[] = [];
afterEach(() => {
  for (const dir of tempDirs.splice(0)) {
    rmSync(dir, { recursive: true, force: true });
  }
});

describe('media-mcp', () => {
  it('exposes domain-scoped tools for image/video/audio', () => {
    expect(MEDIA_MCP_DOMAINS).toEqual(['image', 'video', 'audio']);
    for (const domain of MEDIA_MCP_DOMAINS) {
      const defs = getMediaMcpToolDefinitions(domain);
      expect(defs.length).toBeGreaterThan(0);
      expect(typeof createMediaMcpServer).toBe('function');
    }
    const imageNames = getMediaMcpToolDefinitions('image').map((d) => d.name);
    const audioNames = getMediaMcpToolDefinitions('audio').map((d) => d.name);
    expect(imageNames).toContain('image_generate');
    expect(audioNames).toContain('tts');
    expect(audioNames).not.toContain('image_generate');
  });

  it('rejects workspace escape paths', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'liri-media-mcp-test-'));
    tempDirs.push(dir);
    const outside = join(dir, '..', 'outside-media.png');
    const result = await executeMediaMcpTool(
      'media_info',
      { filePath: outside },
      { workspaceRoot: dir }
    );
    expect(result.isError).toBe(true);
    const payload = JSON.parse(
      String((result.content?.[0] as { text?: string } | undefined)?.text)
    ) as { failureKind?: string };
    expect(payload.failureKind).toBe('workspace_escape');
  });

  it('resources and prompts are available', () => {
    expect(MEDIA_MCP_RESOURCES.length).toBeGreaterThan(0);
    expect(readMediaResource('media://capabilities')).toContain('sharp');
    expect(MEDIA_MCP_PROMPTS.map((p) => p.name)).toEqual(['media-generate']);
    expect(buildMediaPrompt('media-generate', { domain: 'image' })).toContain(
      'image'
    );
    expect(readMediaResource('media://missing')).toBeNull();
  });
});
