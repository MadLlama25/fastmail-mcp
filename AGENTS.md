# AGENTS.md

Guidance for working in `fastmail-mcp`, an unofficial MCP stdio server for Fastmail (JMAP email/contacts, CalDAV calendars, WebDAV file uploads), distributed as a Node package and Claude Desktop `.mcpb` bundle.

## Commands

Requires Node.js >=22 (CI tests 22, 24, 26). No formatter is configured.

- Build / typecheck: `npm run build` (`tsc` → `dist/`; `tsconfig.json` excludes `src/**/*.test.ts`, so tests are not typechecked by `tsc`)
- Lint (type-aware): `npm run lint` (`oxlint --type-aware --deny-warnings`, configured in `.oxlintrc.json`)
- Run all tests: `npm test` (`tsx --test src/*.test.ts` — Node's built-in `node:test`, flat `src/*.test.ts` glob)
- Run one test file: `npx tsx --test src/<name>.test.ts`
- Filter tests by name: `npx tsx --test --test-name-pattern="<pattern>" src/<name>.test.ts`
- Secret & PII scan: `npm run scan:secrets` (tracked files) and `npm run scan:secrets:history` (all git refs)
- Pre-PR / pre-commit verification order (matches CI & release gates): `npm run build && npm run lint && npm test && npm run scan:secrets`
- Optional per-clone pre-commit hook: `git config core.hooksPath .githooks` (runs `scripts/scan-secrets.mjs --staged`)

## Architecture & Module Boundaries

- `src/index.ts` is the sole MCP entrypoint (`SERVER_VERSION`, `server`, tool schemas, unknown-parameter rejection, dispatch, and top-level error redaction). `runServer()` is guarded behind a `realpathSync(process.argv[1])` check so tests can import `{ server }` without starting stdio.
- Pure helper modules (`tool-policy.ts`, `confirm.ts`, `coerce.ts`, `email-format.ts`, `reply.ts`, `signature.ts`, `error-format.ts`, `url-validation.ts`, `safe-fetch.ts`) hold policy, parsing, and formatting logic outside `index.ts` for isolated unit testing.
- Protocol split across clients:
  - `src/jmap-client.ts`: email, attachments, drafts, sending, and Fastmail Masked Email ownership checks (JMAP).
  - `src/contacts-calendar.ts`: subclasses `JmapClient` for JMAP contacts (`ContactCard/*`, falling back to `AddressBook/get` only on unsupported-method errors; resolves `primaryAccounts['urn:ietf:params:jmap:contacts']`). Despite the filename, **calendars do not live here**.
  - `src/caldav-client.ts`: all calendar tools (CalDAV via `tsdav` + `rrule` for recurring-exception pruning). Custom iCalendar parser/patcher must preserve unknown properties, line endings, and folded continuation lines.
  - `src/webdav-files-client.ts`: `save_attachment_to_webdav` using low-level `tsdav` helpers (not `DAVClient`) with segment-validated relative paths under a server-configured HTTPS base URL.

## Toolchain & SDK Conventions

- ESM with `"module": "NodeNext"` / `"moduleResolution": "NodeNext"`: local TypeScript imports must use `.js` extensions (e.g. `./coerce.js`).
- Uses **TypeScript 7** (`tsc` + `oxlint-tsgolint` for type-aware linting; `typescript-eslint` does not support TS 7). Type-aware lint rules apply to files covered by `tsconfig.json` (`src/*.ts`); `src/*.test.ts` and `scripts/*.mjs` receive syntax/correctness rules.
- Uses MCP TypeScript SDK **v2** (`@modelcontextprotocol/server`, `@modelcontextprotocol/client`), not `@modelcontextprotocol/sdk` v1:
  - Throw `ProtocolError` with `ProtocolErrorCode` (not `McpError` / `ErrorCode`).
  - Register handlers with string method names (`'tools/list'`, `'tools/call'`).
  - Tests calling `server._requestHandlers.get('tools/call')` directly must pass `{ mcpReq: { requestState: () => undefined } }` as context (or connect `Client` + `InMemoryTransport` as in `src/masked-authoring.test.ts`).

## Adding or Changing Tools

- Classify every advertised tool in `src/tool-policy.ts` (`TOOL_ANNOTATIONS`); `src/tool-safety.test.ts` fails if any tool returned by `tools/list` is unclassified.
- For high-impact send/delete/overwrite tools, add the tool name to `CONFIRM_GATED_TOOLS` in `src/tool-policy.ts` (which auto-injects the `confirm` schema property) and call `requireConfirmation(...)` in `src/index.ts` before any side effects.
- `tools/call` rejects any argument key absent from the tool's `inputSchema.properties` with `InvalidParams`.
- Coerce lenient/stringified MCP client inputs with `src/coerce.ts` (`coerceRecipients`, `coerceStringArray`, `coerceStrictBool`); use fail-closed `coerceStrictBool` for side-effecting booleans.
- Update `check_function_availability` in `src/index.ts` when adding user-facing tools.
- Env vars exposed through `manifest.json` should use `findEnvValue` (`src/index.ts`) or `confirmationRequired` (`src/confirm.ts`) so `USER_CONFIG_*` fallbacks work and unresolved `${user_config.*}` placeholders are ignored. Every `${user_config.<key>}` in `manifest.json` `server.mcp_config.env` must be declared in `user_config` (verified by `src/version.test.ts`).

## Security, Testing & Secret-Scan Rules

- All outbound HTTP (JMAP, CalDAV, WebDAV) must use `noRedirectFetch` (`src/safe-fetch.ts`) so credentials never follow redirects.
- Register new configured secrets via `registerSecret(...)` (`src/coerce.ts`). Keep `PostSendCleanupError` surfacing as an `isError: true` warning rather than a generic throw so callers do not resend already-submitted mail.
- All unit tests run offline using `node:test` mocks (`globalThis.fetch`, client methods, or `dav` transport) — never make live network calls in `src/*.test.ts`.
- `scripts/scan-secrets.mjs` runs in CI on tracked files and **full git history**. Only use allowlisted placeholder email domains (`example.com`, `example.org`, `example.net`, `test.com`, `fastmail.com`, or `.test`/`.example`/`.invalid` TLDs) in code, tests, and docs. For unavoidably credential-shaped synthetic fixtures, append `allowlist-secret` to that line. See `CONTRIBUTING.md`.
- Pin all GitHub Actions in `.github/workflows/` to full 40-char commit SHAs with version comments and explicit least-privilege `permissions` blocks (`.github/dependabot.yml` refreshes SHA pins monthly).

## Packaging & Releases

- **Version bumps must update 4 files together** (enforced by `src/version.test.ts`):
  1. `package.json` (`version`)
  2. `manifest.json` (`version`)
  3. `src/index.ts` (`SERVER_VERSION`)
  4. `package-lock.json` (root `version` and `packages[''].version`)
- **Auto-release on `main`**: pushing an untagged `package.json` version to `main` triggers `.github/workflows/build-mcpb.yml`, which builds, lints, tests, runs the secret scan, audits prod deps, prunes devDeps, packs and boot-smokes the `.mcpb`, tags `vX.Y.Z`, and creates the GitHub Release. Do not bump versions on `main` unless releasing; use `.github/workflows/create-tag.yml` only for out-of-band tags.
- **`.mcpbignore` patterns**: root-anchor repository directory exclusions with a leading `/` (e.g. `/src/`). Unanchored patterns match inside `node_modules/` and previously broke `.mcpb` startup by stripping `node_modules/debug/src/`. Exclude new root config/doc files here as well.
