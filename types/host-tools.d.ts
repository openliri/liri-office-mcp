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
