/**
 * Typed host-tool boundary declarations for the host-neutral Office MCP Server.
 * The runtime implementations come from vendored @openliri packages; this module
 * pins the dynamic-import surface used by packages/office-mcp/src/tools.ts
 * without routing through `any`.
 */
export class DocGenerateTool {
  constructor(...args: unknown[]);
}
export class FileConvertTool {
  constructor(...args: unknown[]);
}
export function createPDFTool(...args: unknown[]): unknown;
export function createOfficeEditTool(...args: unknown[]): unknown;
export function createDocumentRenderTool(...args: unknown[]): unknown;
export function createDocInspectTool(...args: unknown[]): unknown;
export function createPdfExtractTool(...args: unknown[]): unknown;
export class OfficeEditSessionService {
  constructor(options?: {
    resolveOutputDir?: () => string;
    now?: () => number;
    idFactory?: () => string;
    ttlMs?: number;
  });
  create(filePath: string): Promise<Record<string, unknown>>;
  get(sessionId: string): Promise<Record<string, unknown> | null>;
  undo(
    sessionId: string,
    expectedRevision: number
  ): Promise<Record<string, unknown>>;
  redo(
    sessionId: string,
    expectedRevision: number
  ): Promise<Record<string, unknown>>;
  commit(
    sessionId: string,
    expectedRevision: number,
    options?: { mode?: 'overwrite' | 'copy'; filename?: string }
  ): Promise<Record<string, unknown>>;
  discard(sessionId: string): Promise<void>;
  listPdfOverlays(
    sessionId: string
  ): Promise<Array<Record<string, unknown>>>;
}
