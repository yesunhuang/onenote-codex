# Security Policy

This document describes OneNote Codex's current trust boundaries and known review areas. Publication
of the source is not a claim that the plugin has completed an independent security audit.

## Supported code

Security review should target the `main` branch and the exact plugin version recorded in
`plugins/onenote-codex/.codex-plugin/plugin.json`. Cached or previously installed plugin copies may
contain older code and should not be treated as equivalent without comparing their manifests and
commit hashes.

## Data flow and trust boundaries

1. Codex starts the local MCP server over standard input and output.
2. Device-code authentication communicates with `login.microsoftonline.com`.
3. Notebook, section, page, and HTML operations communicate with
   `https://graph.microsoft.com/v1.0` using the delegated user's token.
4. Native equation conversion, hierarchy changes, and local visual-order inspection automate the
   installed OneNote desktop application through its Windows COM API.
5. Markdown/MathML conversion invokes a local Pandoc executable. The configured executable path is
   therefore part of the trusted computing base.
6. Local images are uploaded to Microsoft Graph as multipart page content. If the caller embeds a
   remote image URL instead, Microsoft or OneNote may retrieve that remote resource.

The source contains no analytics, advertising, telemetry endpoint, or third-party service
integration. Reviewers should verify this statement against the exact commit being assessed.

## Sensitive local state

Runtime state is stored in `%LOCALAPPDATA%\CodexOneNote` by default, or in the directory specified by
`ONENOTE_CODEX_HOME`.

| File | Contents | Sensitivity |
| --- | --- | --- |
| `config.json` | Entra client ID, tenant, and scopes | Configuration; client ID is not a secret |
| `token.json` | Access token, refresh token, and expiry metadata | Secret |
| `pending-auth.json` | Temporary device-code login state | Secret while valid |
| `policy.json` | Approved and denied notebook IDs | Private metadata |
| `pending-writes.json` | Prepared operations, page identifiers, and possibly note content | Secret/private content |

These files are excluded by the repository's `.gitignore`, but ignore rules do not protect copies,
backups, logs, shell history, or files created outside this repository. Restrict the runtime
directory to the current Windows user and do not synchronize it to an untrusted cloud drive.

## Current safeguards

- Notebook access is denied by default.
- Explicit deny entries override read and write entries.
- MCP list tools do not return titles or metadata for unapproved notebooks.
- A page ID is resolved inside an approved notebook before page content is read or changed.
- Existing-page modifications follow the confirmation context supplied by the trusted MCP caller;
  same-task verification repairs intentionally use a confirmation-free context.
- Prepared writes use cryptographically random tokens that expire after ten minutes.
- Prepared writes are cleared after policy reconfiguration.
- Local native-OneNote operations validate the OneNote client URL and the expected page title.
- Runtime JSON writes use a temporary file followed by an atomic rename.
- The repository excludes local note exports, OneNote files, runtime state, and local review
  artifacts.

## Known review areas

The following items deserve explicit review before broader deployment:

- `Notes.ReadWrite` grants Microsoft Graph access beyond the plugin's local notebook allowlist. The
  allowlist is enforced by this code, not by Microsoft Graph.
- OAuth tokens are stored as plaintext JSON under the current user's local application-data
  directory. They are not protected with Windows DPAPI or an operating-system credential vault.
- `pending-writes.json` can temporarily contain full HTML, Markdown-derived content, image payloads,
  and OneNote identifiers.
- The MCP launcher and native bridge invoke local PowerShell scripts with `ExecutionPolicy Bypass`.
  Repository write permissions and plugin update provenance are therefore security-sensitive.
- The native bridge automates the signed-in OneNote desktop application through COM and inherits the
  permissions of the current Windows user.
- The Markdown converter trusts the configured Pandoc executable. A substituted executable would
  run with the current user's privileges.
- Remote image URLs are supported for authoring. Prefer multipart local images when network privacy
  matters.
- Microsoft Graph error bodies are truncated and included in thrown errors for diagnosis. Review
  logs and tool transcripts before sharing them.
- Confirmation is a cooperative policy boundary, not an independently authenticated security
  boundary. The MCP caller supplies `writeContext` and `userConfirmed`; the server does not prove
  that a UI confirmation occurred or bind `verificationFix` to a particular task or prior write.
  Connect only trusted local MCP clients that follow the bundled skill policy.

## Review checklist

Before publishing a release or accepting security-sensitive changes:

1. Search the complete staged tree for access tokens, refresh tokens, client secrets, email
   addresses, absolute user paths, OneNote URLs, and long notebook/page identifiers.
2. Confirm no exported note, screenshot, local Markdown artifact, OneNote file, or runtime JSON file
   is staged.
3. Run every `scripts/test-*.mjs` test and the plugin manifest validator.
4. Inspect changes to authentication, policy, Graph URL construction, subprocess execution, and
   prepared-write confirmation logic manually.
5. Compare the installed plugin manifest with the reviewed source commit after installation.
6. Rotate Microsoft tokens immediately if a secret is ever committed, even if the commit is later
   removed.

## Reporting a vulnerability

Do not disclose suspected vulnerabilities or note data in a public issue. Use a private GitHub
security advisory when enabled, or contact the repository owner through an agreed private channel.
Include the commit hash, affected files, reproduction steps, security impact, and whether any real
OneNote content or credentials were exposed. Redact tokens, notebook IDs, page IDs, and note text.
