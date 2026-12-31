import { describe, expect, it } from 'bun:test';
import { join } from 'node:path';

import {
  executeMailCalendarTool,
  getMailCalendarMcpToolDefinitions,
  MAIL_CALENDAR_MCP_TOOL_NAMES,
  type MailCalendarAdapter,
} from '@openliri/mail-calendar-mcp/tools';
import {
  buildMailCalendarPrompt,
  MAIL_CALENDAR_MCP_PROMPTS,
  MAIL_CALENDAR_MCP_RESOURCES,
  readMailCalendarResource,
} from '@openliri/mail-calendar-mcp/content';
import { createMailCalendarMcpServer } from '@openliri/mail-calendar-mcp/server';

function contentText(result: { content?: unknown }): string {
  const first = Array.isArray(result.content) ? result.content[0] : undefined;
  if (first && typeof first === 'object' && 'text' in first) {
    return String((first as { text?: unknown }).text ?? '');
  }
  return '';
}

describe('mail-calendar-mcp', () => {
  it('exposes tools/resources/prompts', () => {
    const defs = getMailCalendarMcpToolDefinitions();
    expect(defs.map((def) => def.name)).toEqual([
      ...MAIL_CALENDAR_MCP_TOOL_NAMES,
    ]);
    for (const def of defs) {
      expect(def.description?.length ?? 0).toBeLessThanOrEqual(800);
    }
    expect(typeof createMailCalendarMcpServer).toBe('function');
    expect(MAIL_CALENDAR_MCP_RESOURCES.length).toBeGreaterThan(0);
    for (const resource of MAIL_CALENDAR_MCP_RESOURCES) {
      expect(readMailCalendarResource(resource.uri)).toBeTruthy();
    }
    expect(MAIL_CALENDAR_MCP_PROMPTS.map((p) => p.name)).toEqual([
      'mail-triage',
      'calendar-plan',
    ]);
    expect(buildMailCalendarPrompt('mail-triage', { query: 'hello' })).toContain('hello');
    expect(readMailCalendarResource('mail-calendar://missing')).toBeNull();
  });

  it('returns structured env_unavailable without adapter', async () => {
    const result = await executeMailCalendarTool(
      'mail_send',
      { to: 'a@example.com', subject: 'Hi', body: 'hello' },
      { workspaceRoot: '/tmp/ws' }
    );
    expect(result.isError).toBe(true);
    const payload = JSON.parse(contentText(result)) as {
      failureKind?: string;
    };
    expect(payload.failureKind).toBe('env_unavailable');
  });

  it('rejects escaped attachment paths and supports injected adapter', async () => {
    const calls: string[] = [];
    const adapter: MailCalendarAdapter = {
      async sendMail(args) {
        calls.push(`mail:${args.subject}`);
        return { messageId: 'm-1', accepted: ['a@example.com'], rejected: [] };
      },
      async addEvent(event) {
        calls.push(`cal:${event.summary}`);
        return { id: 'e-1', ...event };
      },
      async listEvents() {
        return [];
      },
      async updateEvent(event) {
        return { id: event.id ?? 'e-1', ...event };
      },
      async deleteEvent(id) {
        return { deleted: true, id };
      },
    };
    const escaped = await executeMailCalendarTool(
      'mail_send',
      {
        to: 'a@example.com',
        subject: 'Hi',
        body: 'hello',
        attachments: [join('..', 'secret.txt')],
      },
      { workspaceRoot: '/tmp/ws', adapter }
    );
    expect(escaped.isError).toBe(true);
    const payload = JSON.parse(contentText(escaped)) as {
      failureKind?: string;
    };
    expect(payload.failureKind).toBe('workspace_escape');

    const sent = await executeMailCalendarTool(
      'mail_send',
      { to: 'a@example.com', subject: 'Report', body: 'hello' },
      { workspaceRoot: '/tmp/ws', adapter }
    );
    expect(sent.isError).not.toBe(true);
    expect(contentText(sent)).toContain('m-1');

    const added = await executeMailCalendarTool(
      'calendar_add',
      {
        summary: 'Review',
        start: '2026-12-31T10:00:00Z',
        end: '2026-12-31T11:00:00Z',
      },
      { workspaceRoot: '/tmp/ws', adapter }
    );
    expect(contentText(added)).toContain('e-1');
    expect(calls).toEqual(['mail:Report', 'cal:Review']);
  });
});


