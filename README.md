# OneNote Codex

OneNote Codex is a privacy-oriented Codex plugin for reading and editing explicitly approved
Microsoft OneNote notebooks. This repository is packaged as a Codex Git marketplace so the plugin
can be installed directly from GitHub and reviewed as a self-contained source tree.

The plugin combines Microsoft Graph with the local Windows OneNote API. Graph provides notebook,
section, page, and HTML access. The local OneNote bridge preserves editable native equations,
subpage placement, and visual ordering that Graph HTML alone cannot reliably reproduce.

## Repository layout

```text
.
|-- .agents/plugins/marketplace.json   Codex marketplace manifest
|-- plugins/onenote-codex/             Complete plugin source
|   |-- .codex-plugin/plugin.json      Plugin manifest
|   |-- .mcp.json                      Local MCP server definition
|   |-- docs/                          Authoring and round-trip references
|   |-- examples/                      Safe synthetic examples
|   |-- scripts/                       Server, converters, helpers, and tests
|   `-- skills/onenote/SKILL.md        Codex operating policy
|-- README.md                          Installation and usage guide
`-- SECURITY.md                        Privacy model and review notes
```

No exported notebook, page content, authentication token, OneNote identifier, or local policy file
is included in the repository.

## Capabilities

- Deny-by-default notebook access with separate read, write, and explicit deny lists.
- Contextual confirmation for modifications to existing pages.
- OneNote-to-Markdown and Markdown-to-OneNote round trips.
- Ordered and nested list preservation, including recovery from legacy OneNote DOM reordering.
- Editable native OneNote equations, staged formula conversion, and readback verification.
- Rich text, tables, links, and multipart local images.
- New pages, subpages, targeted patches, interrupted-write recovery, and layout repair.
- Dependency-free Node.js MCP server and test suite, except for the documented Pandoc requirement
  used by Markdown/MathML conversion.

## Requirements

- Windows 10 or later.
- Microsoft OneNote desktop installed and signed in.
- Codex with local plugin support.
- PowerShell 5.1 or later.
- Node.js 22 or later. Codex's bundled Node.js runtime is detected automatically when available.
- Pandoc available on `PATH`, or its executable path supplied through `PANDOC_PATH`.
- A Microsoft Entra public-client application with device-code flow enabled and delegated
  `Notes.ReadWrite` plus `offline_access` permissions.

## Install from GitHub

The local-clone workflow is recommended because it leaves the exact reviewed source visible on
disk and makes the configuration helper easy to run.

```powershell
git clone https://github.com/yesunhuang/onenote-codex.git
Set-Location .\onenote-codex
codex plugin marketplace add .
codex plugin add onenote-codex@onenote-codex
```

SSH cloning is also available for contributors who have configured GitHub SSH access:

```powershell
git clone git@github.com:yesunhuang/onenote-codex.git
```

After installation, start a new Codex task so it can load the plugin's MCP tools and OneNote skill.

## Configure Microsoft access

1. In Microsoft Entra, register a public/native client application.
2. Enable device-code/public-client authentication.
3. Add delegated Microsoft Graph permissions `Notes.ReadWrite` and `offline_access`.
4. Run the configuration helper from the cloned repository:

```powershell
.\plugins\onenote-codex\scripts\configure-onenote.ps1
```

5. Enter the application client ID and complete Microsoft's device-code sign-in.
6. Assign notebooks to the read, write, or deny lists. Write access also grants read access, and
   deny always takes precedence.

The configuration helper stores runtime state outside the repository by default:

```text
%LOCALAPPDATA%\CodexOneNote
```

Set `ONENOTE_CODEX_HOME` to use another directory. See [SECURITY.md](SECURITY.md) before changing
that location or backing it up.

## Typical use

The plugin is designed to be driven through natural-language Codex requests. Examples:

- "List the sections in my approved research notebook."
- "Export this approved OneNote page to Markdown and keep the Markdown file for review."
- "Create a new page from this Markdown in the same section, then verify the saved result."
- "Prepare a patch for this existing page and show me exactly what will change before applying it."

Relevant MCP tools include:

- `onenote_list_notebooks`, `onenote_list_sections`, and `onenote_list_pages`
- `onenote_export_page_markdown` and `onenote_convert_markdown`
- `onenote_prepare_create_page_from_markdown`
- `onenote_prepare_resume_markdown_page`
- `onenote_prepare_patch_page`
- `onenote_apply_prepared_write`
- `onenote_get_page_content` and `onenote_inspect_page_content`

Existing-page changes use prepared write tokens that expire after ten minutes. Confirmation is a
policy boundary implemented cooperatively by the bundled skill and the MCP caller: the caller
classifies a write as `modifyExistingPage` or `verificationFix` and supplies `userConfirmed` when
applying it. The server follows those supplied fields; it does not independently authenticate a UI
confirmation or prove that a verification fix belongs to the current task. Connect only trusted
local MCP clients and keep the bundled skill policy enabled.

## Markdown round-trip workflow

For the most reliable round trip:

1. Export the source page with `onenote_export_page_markdown` and save the returned Markdown.
2. Review the Markdown locally before creating or patching any page.
3. Prepare a new page with `onenote_prepare_create_page_from_markdown`.
4. Apply the prepared token.
5. Read the created page back and verify structure, list order, formula counts, and truncation state.
6. Use `onenote_prepare_resume_markdown_page` only when a staged native-equation conversion was
   interrupted.

The exporter uses local OneNote XML when needed to recover the visual order of legacy list items.
Display equations nested inside list items are kept with their parent item instead of being emitted
as detached blocks. Detailed normalization rules are in
[Markdown round trips](plugins/onenote-codex/docs/markdown-roundtrip.md).

## Command-line converters

The same conversion path can be inspected without writing to OneNote:

```powershell
node .\plugins\onenote-codex\scripts\build-onenote-markdown.mjs source.md payload.json --title "Page title"
node .\plugins\onenote-codex\scripts\export-onenote-markdown.mjs readback.html exported.md
```

Rich-content payloads can be built and inspected with:

```powershell
node .\plugins\onenote-codex\scripts\build-onenote-content.mjs `
  .\plugins\onenote-codex\examples\rich-page.json payload.json
node .\plugins\onenote-codex\scripts\inspect-onenote-content.mjs readback.html
```

Generated payloads and exported notes may contain private content. Keep them outside the repository
or under an ignored `artifacts/` or `exports/` directory.

## Tests

Run the six local test suites from the repository root:

```powershell
$tests = Get-ChildItem .\plugins\onenote-codex\scripts\test-*.mjs | Sort-Object Name
$tests | ForEach-Object { node $_.FullName }
```

Validate the plugin manifest with the validator bundled with Codex's `plugin-creator` skill:

```powershell
python "$env:USERPROFILE\.codex\skills\.system\plugin-creator\scripts\validate_plugin.py" `
  .\plugins\onenote-codex
```

## Privacy and security summary

- The MCP server exposes only notebooks listed in the local policy; unconfigured notebooks are
  denied, and explicit deny entries win over all other entries.
- Microsoft authentication is delegated user authentication. The plugin does not use an app-only
  credential or client secret.
- Access and refresh tokens are stored locally as JSON and are never intended for source control.
- Note content is sent to Microsoft Graph when pages are read or written. Native equation and
  hierarchy operations also use the local OneNote desktop COM API.
- Multipart local images avoid requiring a public image host. Explicit remote image URLs can still
  cause Microsoft or OneNote to retrieve those URLs.
- Repository visibility and ignore rules do not protect runtime tokens or exported note files
  copied elsewhere.

Read [SECURITY.md](SECURITY.md) for the full data-flow description, known review areas, and the
release checklist.

## Known limitations

- Native equation conversion, subpage hierarchy repair, and visual-order recovery require Windows
  OneNote desktop.
- OneNote and Microsoft Graph normalize HTML and may replace generated element IDs after a write.
- Very complex TeX can exceed what OneNote's native MathML importer preserves. The original TeX is
  retained in the conversion metadata, and callers should verify any fallback rendering.
- The Microsoft Graph permission is broader than the plugin's notebook allowlist. The allowlist is
  an application-level control and must be included in the security review.

More detail is available in the plugin documentation:

- [Plugin reference](plugins/onenote-codex/README.md)
- [Markdown round trips](plugins/onenote-codex/docs/markdown-roundtrip.md)
- [Patching and verification](plugins/onenote-codex/docs/patching-and-verification.md)
- [Rich-content authoring](plugins/onenote-codex/docs/rich-content-authoring.md)

## License

OneNote Codex is available under the [MIT License](LICENSE).
