import { afterEach, describe, expect, it } from 'bun:test';
import {
  existsSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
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

function buildMinimalPdf(): Buffer {
  const stream = '0 0 1 rg 20 20 100 100 re f';
  const bodies: Record<number, string> = {
    1: '<< /Type /Catalog /Pages 2 0 R >>',
    2: '<< /Type /Pages /Kids [3 0 R] /Count 1 >>',
    3: '<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 500] /Contents 4 0 R >>',
    4: `<< /Length ${stream.length} >>\nstream\n${stream}\nendstream`,
  };
  let pdf = '%PDF-1.4\n';
  const offsets = new Array<number>(5).fill(0);
  for (let n = 1; n <= 4; n++) {
    offsets[n] = pdf.length;
    pdf += `${n} 0 obj\n${bodies[n]}\nendobj\n`;
  }
  const xrefStart = pdf.length;
  pdf += 'xref\n0 5\n0000000000 65535 f \n';
  for (let n = 1; n <= 4; n++) {
    pdf += `${String(offsets[n]).padStart(10, '0')} 00000 n \n`;
  }
  pdf += `trailer\n<< /Size 5 /Root 1 0 R >>\nstartxref\n${xrefStart}\n%%EOF\n`;
  return Buffer.from(pdf, 'latin1');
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

  it('office_session：创建草稿会话、工具写入草稿并在发布后覆盖原文件', async () => {
    const dir = makeTempDir();
    const pdfPath = join(dir, 'doc.pdf');
    writeFileSync(pdfPath, buildMinimalPdf());
    const before = readFileSync(pdfPath);

    const created = await executeOfficeMcpTool(
      'office_session',
      { action: 'create', file_path: 'doc.pdf' },
      { workspaceRoot: dir }
    );
    expect(created.isError).not.toBe(true);
    const createdPayload = JSON.parse(contentText(created)) as {
      ok: boolean;
      data: { id: string; revision: number; draftPath: string };
    };
    expect(createdPayload.ok).toBe(true);
    expect(createdPayload.data.revision).toBe(0);
    expect(existsSync(createdPayload.data.draftPath)).toBe(true);

    const rotate = await executeOfficeMcpTool(
      'pdf',
      { action: 'rotate', filepath: 'doc.pdf', pages: '1', rotation: 90 },
      { workspaceRoot: dir }
    );
    expect(rotate.isError).not.toBe(true);
    expect(readFileSync(pdfPath).equals(before)).toBe(true);

    const overlayEdit = await executeOfficeMcpTool(
      'pdf',
      {
        action: 'text_overlay',
        filepath: 'doc.pdf',
        page: 1,
        text: 'MCP-OVERLAY',
        x: 100,
        y: 200,
      },
      { workspaceRoot: dir }
    );
    expect(overlayEdit.isError).not.toBe(true);

    const overlaysResult = await executeOfficeMcpTool(
      'office_session',
      { action: 'overlays', session_id: createdPayload.data.id },
      { workspaceRoot: dir }
    );
    expect(overlaysResult.isError).not.toBe(true);
    const overlaysPayload = JSON.parse(contentText(overlaysResult)) as {
      data: {
        revision: number;
        count: number;
        overlays: Array<{ action: string; text?: string; revision: number }>;
      };
    };
    expect(overlaysPayload.data.revision).toBe(2);
    expect(overlaysPayload.data.count).toBe(1);
    expect(overlaysPayload.data.overlays[0]?.action).toBe('text_overlay');
    expect(overlaysPayload.data.overlays[0]?.text).toBe('MCP-OVERLAY');
    const overlayRevision = overlaysPayload.data.overlays[0]!.revision;

    const overlayUpdate = await executeOfficeMcpTool(
      'pdf',
      {
        action: 'update_overlay',
        filepath: 'doc.pdf',
        target_revision: overlayRevision,
        x: 150,
        text: 'MCP-UPDATED',
        bold: true,
        text_shadow: true,
      },
      { workspaceRoot: dir }
    );
    expect(overlayUpdate.isError).not.toBe(true);
    const overlaysAfterUpdate = await executeOfficeMcpTool(
      'office_session',
      { action: 'overlays', session_id: createdPayload.data.id },
      { workspaceRoot: dir }
    );
    const updatedPayload = JSON.parse(contentText(overlaysAfterUpdate)) as {
      data: {
        revision: number;
        overlays: Array<{
          x?: number;
          text?: string;
          bold?: boolean;
          textShadow?: boolean;
        }>;
      };
    };
    expect(updatedPayload.data.revision).toBe(3);
    expect(updatedPayload.data.overlays[0]?.x).toBe(150);
    expect(updatedPayload.data.overlays[0]?.text).toBe('MCP-UPDATED');
    expect(updatedPayload.data.overlays[0]?.bold).toBe(true);
    expect(updatedPayload.data.overlays[0]?.textShadow).toBe(true);

    const overlayDelete = await executeOfficeMcpTool(
      'pdf',
      {
        action: 'delete_overlay',
        filepath: 'doc.pdf',
        target_revision: overlayRevision,
      },
      { workspaceRoot: dir }
    );
    expect(overlayDelete.isError).not.toBe(true);
    const overlaysAfterDelete = await executeOfficeMcpTool(
      'office_session',
      { action: 'overlays', session_id: createdPayload.data.id },
      { workspaceRoot: dir }
    );
    const deletedPayload = JSON.parse(contentText(overlaysAfterDelete)) as {
      data: { revision: number; count: number };
    };
    expect(deletedPayload.data.revision).toBe(4);
    expect(deletedPayload.data.count).toBe(0);

    const got = await executeOfficeMcpTool(
      'office_session',
      { action: 'get', session_id: createdPayload.data.id },
      { workspaceRoot: dir }
    );
    expect(got.isError).not.toBe(true);
    const gotPayload = JSON.parse(contentText(got)) as {
      data: { revision: number };
    };
    expect(gotPayload.data.revision).toBe(4);

    const conflict = await executeOfficeMcpTool(
      'office_session',
      {
        action: 'commit',
        session_id: createdPayload.data.id,
        expected_revision: 0,
        mode: 'overwrite',
      },
      { workspaceRoot: dir }
    );
    expect(conflict.isError).toBe(true);
    expect(
      (JSON.parse(contentText(conflict)) as { code?: string }).code
    ).toBe('REVISION_CONFLICT');

    const committed = await executeOfficeMcpTool(
      'office_session',
      {
        action: 'commit',
        session_id: createdPayload.data.id,
        expected_revision: 4,
        mode: 'overwrite',
      },
      { workspaceRoot: dir }
    );
    expect(committed.isError).not.toBe(true);
    expect(readFileSync(pdfPath).equals(before)).toBe(false);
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

