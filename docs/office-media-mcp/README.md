# Office / Mail-Calendar MCP

独立仓库：`openliri/liri-office-mcp`

- `packages/office-mcp`：Office / PDF / 文档 MCP Server
- `packages/mail-calendar-mcp`：Mail / Calendar MCP Server
- `packages/mcp-http`：共享 Streamable HTTP 传输层

Media MCP Server（`media-mcp`）已拆分至独立仓库：
https://github.com/openliri/liri-media-mcp

## 启动

```bash
bun run packages/office-mcp/src/server.ts
MCP_HTTP_AUTH_TOKEN=dev-token bun run packages/office-mcp/src/httpServer.ts
```
