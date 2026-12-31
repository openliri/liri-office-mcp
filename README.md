# liri-office-mcp

Liri Office / Media MCP Servers repository.

> Status: repository initialized; package migration is pending. The split plan is
> tracked in [`docs/plans/office-media-mcp-repo-split-20261231.md`](docs/plans/office-media-mcp-repo-split-20261231.md).

## Planned packages

- `packages/mcp-http` — shared Streamable HTTP transport (Bearer auth, `/healthz`, session cleanup)
- `packages/office-mcp` — Office / PDF document MCP Server
- `packages/media-mcp` — Media image/video/audio MCP Server
- `packages/mail-calendar-mcp` — Mail / Calendar MCP Server

## Scope

This repository owns the MCP Server execution layer only. Liri keeps host
permissions, approvals, credentials, UI extensions, and workspace integration.

## Security

- HTTP mode requires `Authorization: Bearer <MCP_HTTP_AUTH_TOKEN>` for `/mcp`.
- Non-loopback HTTP hosts fail closed without a token.
- Tool outputs use workspace artifact paths; never inline base64 or credentials.
