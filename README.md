# liri-office-mcp

Host-neutral Office / Mail-Calendar MCP Servers for Liri and any MCP host.

> Media MCP Server (`media-mcp`) is maintained separately at
> [openliri/liri-media-mcp](https://github.com/openliri/liri-media-mcp).
> This repository intentionally excludes media tools so users can install and
> deploy office and media capabilities independently.

## Packages

- `packages/mcp-http` — shared Streamable HTTP transport (`Bearer auth`, `/healthz`, stateful sessions)
- `packages/office-mcp` — Office / PDF / document MCP Server
- `packages/mail-calendar-mcp` — Mail / Calendar MCP Server

## Setup

```bash
bun install --frozen-lockfile
bun run typecheck
bun test
bun run smoke
```

## Run

```bash
# stdio
bun run packages/office-mcp/src/server.ts
bun run packages/mail-calendar-mcp/src/server.ts

# Streamable HTTP (default 127.0.0.1:3333/mcp)
MCP_HTTP_AUTH_TOKEN=dev-token \
  bun run packages/office-mcp/src/httpServer.ts
```

- Non-loopback HTTP hosts require `MCP_HTTP_AUTH_TOKEN` (fail-closed).
- Health check: `GET /healthz`.
- Tool outputs use workspace artifact paths; never inline base64 or credentials.

## Deployment

Docker: `docker build -f deploy/mcp-http/Dockerfile -t liri-office-mcp .`

## Scope

This repository owns the Office/Mail MCP Server execution layer only. Liri keeps
host permissions, approvals, credentials, UI extensions, capability packs, and
workspace integration.
