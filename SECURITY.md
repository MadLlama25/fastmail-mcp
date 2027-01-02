# Security Policy

## Supported versions

Security fixes ship in the latest release of `fastmail-mcp` (the npm package /
`.mcpb` bundle) and on `main`. Please reproduce on the latest release or `main`
before reporting.

## Reporting a vulnerability

Report privately through GitHub's [private vulnerability reporting](https://github.com/MadLlama25/fastmail-mcp/security/advisories/new)
(**Security → Report a vulnerability**). Please do not open a public issue,
discussion or pull request for a suspected vulnerability.

Include:

- affected version (or commit SHA) and how you run the server (MCP client, MCPB
  bundle or a clone);
- the tool or configuration involved (`FASTMAIL_REQUIRE_CONFIRM`,
  `FASTMAIL_DOWNLOAD_DIR`, `FASTMAIL_WEBDAV_*`, `FASTMAIL_ALLOW_UNSAFE_BASE_URL`);
- a minimal reproduction and the impact you believe it has.

You can expect an initial acknowledgement within a few days. Confirmed issues get
a fix plus a GitHub Security Advisory that credits the reporter unless you prefer
otherwise. This is a single-maintainer project with no bug bounty.

## In scope

- Credential handling: leakage of the Fastmail API token, CalDAV or WebDAV
  credentials in tool output, error messages, logs, or from the MCPB manifest.
- URL handling: credentialed requests to a host other than the configured
  Fastmail endpoint, redirect-based credential forwarding, or validation bypasses
  in session/discovery URLs (`apiUrl`, `downloadUrl`, `uploadUrl`).
- File confinement escapes in `download_attachment`, attachment upload via
  `localPath`, and WebDAV writes (path traversal, symlink escape, overwrite
  outside the configured directory).
- Bypasses of `FASTMAIL_REQUIRE_CONFIRM`, of the unknown-parameter rejection, or
  of the tool annotations in `tools/list`.
- Vulnerabilities in the runtime dependencies that ship in the `.mcpb` bundle.

## Out of scope

- Issues in Fastmail's own service or apps (report them to Fastmail).
- Anything that requires an attacker to already control the local machine, the
  MCP client configuration, or the API token.
- Behaviour that only works when a documented opt-in is explicitly set
  (`FASTMAIL_ALLOW_UNSAFE_BASE_URL`, `FASTMAIL_ENABLE_TEST_TOOLS`,
  `FASTMAIL_REQUIRE_CONFIRM` left unset).
- Prompt-injection scenarios whose only effect is calling tools the user has
  already made available; the server's design assumes the MCP client/assistant is
  the trust boundary (see "Prompt-injection safety" in the README).

## Hardening checklist for users

- Use a Fastmail app password scoped to the access you need, not your account
  password.
- Set `FASTMAIL_REQUIRE_CONFIRM` (MCPB: **Require Confirmation**) so send and
  delete calls need `confirm: true`.
- Point `FASTMAIL_DOWNLOAD_DIR` at a dedicated directory.
- Prefer the MCPB bundle or a clone over installing from an unvetted source.
