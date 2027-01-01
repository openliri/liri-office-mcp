import { resolve } from 'node:path';
import { OfficeEditSessionService } from '@openliri/office-doc/edit/OfficeEditSessionService';

const services = new Map<string, OfficeEditSessionService>();

export function getOfficeMcpSessionService(
  workspaceRoot: string
): OfficeEditSessionService {
  const root = resolve(workspaceRoot);
  let service = services.get(root);
  if (!service) {
    service = new OfficeEditSessionService({
      resolveOutputDir: () => root,
    });
    services.set(root, service);
  }
  return service;
}

export interface OfficeSessionActionOutcome {
  ok: boolean;
  data?: Record<string, unknown>;
  error?: string;
  code?: string;
  currentRevision?: number;
}

function sessionErrorOutcome(err: unknown): OfficeSessionActionOutcome {
  const record =
    err && typeof err === 'object'
      ? (err as { code?: unknown; currentRevision?: unknown })
      : {};
  return {
    ok: false,
    error: err instanceof Error ? err.message : String(err),
    ...(typeof record.code === 'string' ? { code: record.code } : {}),
    ...(typeof record.currentRevision === 'number'
      ? { currentRevision: record.currentRevision }
      : {}),
  };
}

function strArg(
  args: Record<string, unknown>,
  key: string
): string {
  const value = args[key];
  return typeof value === 'string' ? value.trim() : '';
}

export async function executeOfficeSessionAction(
  workspaceRoot: string,
  args: Record<string, unknown>
): Promise<OfficeSessionActionOutcome> {
  const action = strArg(args, 'action').toLowerCase();
  const sessionId = strArg(args, 'session_id');
  const service = getOfficeMcpSessionService(workspaceRoot);
  try {
    switch (action) {
      case 'create': {
        const filePath = strArg(args, 'file_path');
        if (!filePath) {
          return {
            ok: false,
            error: 'file_path 必填',
            code: 'INVALID_ARGUMENT',
          };
        }
        const session = await service.create(filePath);
        return {
          ok: true,
          data: session as unknown as Record<string, unknown>,
        };
      }
      case 'get': {
        if (!sessionId) {
          return {
            ok: false,
            error: 'session_id 必填',
            code: 'INVALID_ARGUMENT',
          };
        }
        const session = await service.get(sessionId);
        if (!session) {
          return {
            ok: false,
            error: '编辑会话不存在',
            code: 'SESSION_NOT_FOUND',
          };
        }
        return {
          ok: true,
          data: session as unknown as Record<string, unknown>,
        };
      }
      case 'overlays': {
        if (!sessionId) {
          return {
            ok: false,
            error: 'session_id 必填',
            code: 'INVALID_ARGUMENT',
          };
        }
        const session = await service.get(sessionId);
        if (!session) {
          return {
            ok: false,
            error: '编辑会话不存在',
            code: 'SESSION_NOT_FOUND',
          };
        }
        const overlays = await service.listPdfOverlays(sessionId);
        return {
          ok: true,
          data: {
            sessionId,
            revision: session.revision,
            count: overlays.length,
            overlays,
          },
        };
      }
      case 'undo':
      case 'redo':
      case 'commit': {
        if (!sessionId) {
          return {
            ok: false,
            error: 'session_id 必填',
            code: 'INVALID_ARGUMENT',
          };
        }
        const expectedRevision = args['expected_revision'];
        if (
          typeof expectedRevision !== 'number' ||
          !Number.isInteger(expectedRevision)
        ) {
          return {
            ok: false,
            error: 'expected_revision 必填且必须为整数',
            code: 'INVALID_ARGUMENT',
          };
        }
        if (action === 'undo') {
          const result = await service.undo(sessionId, expectedRevision);
          return {
            ok: true,
            data: result as unknown as Record<string, unknown>,
          };
        }
        if (action === 'redo') {
          const result = await service.redo(sessionId, expectedRevision);
          return {
            ok: true,
            data: result as unknown as Record<string, unknown>,
          };
        }
        const modeRaw = strArg(args, 'mode');
        const copyName = strArg(args, 'copy_name');
        const result = await service.commit(sessionId, expectedRevision, {
          ...(modeRaw === 'copy' || modeRaw === 'overwrite'
            ? { mode: modeRaw }
            : {}),
          ...(copyName ? { filename: copyName } : {}),
        });
        return {
          ok: true,
          data: result as unknown as Record<string, unknown>,
        };
      }
      case 'discard': {
        if (!sessionId) {
          return {
            ok: false,
            error: 'session_id 必填',
            code: 'INVALID_ARGUMENT',
          };
        }
        await service.discard(sessionId);
        return { ok: true, data: { sessionId, discarded: true } };
      }
      default:
        return {
          ok: false,
          error: `未知会话操作：${action || '(空)'}`,
          code: 'INVALID_ARGUMENT',
        };
    }
  } catch (err) {
    return sessionErrorOutcome(err);
  }
}
