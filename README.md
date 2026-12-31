# liri-office-mcp

Host-neutral Office / Media / Mail-Calendar MCP Servers for Liri and any MCP host.

## Packages

- `packages/mcp-http` — shared Streamable HTTP transport (`Bearer auth`, `/healthz`, stateful sessions)
- `packages/office-mcp` — Office / PDF / document MCP Server
- `packages/media-mcp` — Media image / video / audio MCP Server
- `packages/mail-calendar-mcp` — Mail / Calendar MCP Server

## Setup

```bash
bun install --frozen-lockfile
bun run typecheck
bun test
```

> Cross-repository runtime dependencies (`@openliri/infra`, `@openliri/office`,
> `@openliri/tool-office`, `@openliri/tool-media`, etc.) are pinned in root
> `package.json#overrides` to the `v0.1.0-deps` GitHub Release tarball bundle.
> See `docs/plans/office-media-mcp-repo-split-20261231.md` for the split plan.

## Run MCP Servers

### stdio

```bash
bun run packages/office-mcp/src/server.ts
MEDIA_MCP_DOMAIN=image bun run packages/media-mcp/src/server.ts
bun run packages/mail-calendar-mcp/src/server.ts
```

### Streamable HTTP

```bash
# office (127.0.0.1:3333/mcp)
MCP_HTTP_AUTH_TOKEN=dev-token \
  bun run packages/office-mcp/src/httpServer.ts

# media image (127.0.0.1:3334/mcp)
MCP_HTTP_AUTH_TOKEN=dev-token \
MEDIA_MCP_DOMAIN=image \
  bun run packages/media-mcp/src/httpServer.ts
```

- Non-loopback hosts require `MCP_HTTP_AUTH_TOKEN` (fail-closed).
- Health check: `GET /healthz`.
- All `/mcp` requests require `Authorization: Bearer <token>` when a token is configured.

## Smoke Tests

```bash
# stdio: office + media image/video/audio
bun run smoke

# HTTP client against a running server
MCP_HTTP_AUTH_TOKEN=dev-token \
  bun run scripts/smoke-mcp-http.ts http://127.0.0.1:3333/mcp
```

## Docs

- [Office / Media MCP protocol & operations](docs/office-media-mcp/README.md)
- [Remote deployment guide](docs/office-media-mcp/remote-deployment.md)
- [Repository split plan](docs/plans/office-media-mcp-repo-split-20261231.md)

## Scope

This repository owns the MCP Server execution layer only. Liri keeps host
permissions, approvals, credentials, UI extensions, capability packs, and
workspace integration.

## Security

- Tool outputs use workspace artifact paths; never inline base64 or credentials.
- Path traversal returns structured `workspace_escape`.
- `mail-calendar-mcp` requires a host-injected `MailCalendarAdapter`; without it
  calls fail with structured `env_unavailable`.
- Never commit API keys, SMTP passwords, OAuth tokens, or user data.
