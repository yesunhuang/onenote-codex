# OneNote Codex

Local Codex plugin that exposes a OneNote MCP server backed by Microsoft Graph.

## Safety model

- Microsoft Graph authorization is delegated user auth, not app-only auth.
- The MCP server defaults to denying every notebook.
- The setup script lets the user choose read, write, and deny notebook IDs.
- Deny wins over read and write.
- MCP tools never return titles or metadata for unapproved notebooks.
- Page writes use prepared tokens. New pages and same-task readback fixes apply immediately; the
  bundled skill asks for explicit confirmation before other existing-page modifications.

Confirmation is a cooperative policy boundary. The MCP caller supplies `writeContext` and
`userConfirmed`, and the server follows those values without independently authenticating a UI
confirmation or proving that a verification fix belongs to the current task. Connect only trusted
local MCP clients that follow the bundled skill policy.

## Setup

1. Register an app in Microsoft Entra.
   - Supported account type: your choice, usually personal + work/school.
   - Public client/native app enabled.
   - Device code flow allowed.
   - Microsoft Graph delegated permissions: `Notes.ReadWrite` and `offline_access`.

2. Run the configuration helper:

```powershell
.\scripts\configure-onenote.ps1
```

3. Paste the Application (client) ID when prompted.

4. Sign in at the URL shown by Microsoft, then choose notebook access:
   - read: Codex can read pages and sections
   - write: Codex can read and prepare edits
   - deny: Codex cannot access, even if listed elsewhere

The helper stores only notebook IDs in the access policy.

## Runtime storage

By default, runtime data is stored under:

- Windows: `%LOCALAPPDATA%\CodexOneNote`
- Other systems: `~/.codex-onenote`

Set `ONENOTE_CODEX_HOME` to override this location.

## MCP tools

- `onenote_auth_begin`
- `onenote_auth_complete`
- `onenote_policy_status`
- `onenote_list_notebooks`
- `onenote_list_sections`
- `onenote_list_pages`
- `onenote_build_rich_content`
- `onenote_convert_markdown`
- `onenote_export_page_markdown`
- `onenote_get_page_content`
- `onenote_inspect_page_content`
- `onenote_inspect_local_math_layout`
- `onenote_prepare_create_page`
- `onenote_prepare_create_page_from_markdown`
- `onenote_prepare_resume_markdown_page`
- `onenote_prepare_patch_page`
- `onenote_prepare_compact_math_layout`
- `onenote_apply_prepared_write`

Both prepare tools accept an optional `imageParts` array. Each item contains `name`, `mimeType`,
and base64 data; the HTML references it with `src="name:<name>"`. The server sends these parts as a
multipart Microsoft Graph request, so local images no longer need to be hosted on the public web.

## Rich-content authoring gadgets

The plugin includes two dependency-free command-line helpers:

```powershell
node .\scripts\build-onenote-content.mjs .\examples\rich-page.json payload.json
node .\scripts\inspect-onenote-content.mjs readback.html
```

The builder turns a small JSON document model into `htmlBody`, `nativeMathParts`, and any multipart `imageParts`. It
supports mixed prose and native OneNote MathML, bordered tables, lists, local or public images, and
hyperlinks. The inspector counts those elements in saved OneNote HTML and reports malformed MathML
arity. See [Rich-content authoring](docs/rich-content-authoring.md) for the schema and examples.

## Bidirectional Markdown transcription

The MCP server natively supports both directions:

- `onenote_export_page_markdown` reads a complete approved page, removes OneNote-generated IDs and
  positional layout, infers inline equations from their prose context, and converts native MathML to
  TeX math environments.
- `onenote_prepare_create_page_from_markdown` compiles Markdown to OneNote HTML and editable native
  equations. Applying its token performs any required formula staging, subpage placement, layout
  compaction, and final formula/readback verification automatically.
- `onenote_prepare_resume_markdown_page` safely finishes a page whose marker-to-equation conversion
  was interrupted. It rebinds saved markers by formula order and follows normal existing-page
  confirmation rules; same-task recovery can use `verificationFix`.
- `onenote_convert_markdown` exposes the conversion payload without writing a page.

The same converters are available as dependency-free command-line gadgets:

```powershell
node .\scripts\build-onenote-markdown.mjs source.md payload.json --title "Page title"
node .\scripts\export-onenote-markdown.mjs readback.html exported.md
```

The importer fails on malformed TeX, converts every successful formula to an independent native
MathML part, and preserves source TeX in `altText`. Pages over the 200-object write limit receive safe
staged batches. The exporter deliberately merges adjacent OneNote math fragments into one semantic
Markdown formula when they form a single expression. Both directions report formula counts and fail
if raw/uncompiled math survives. Pandoc must be installed or supplied with `PANDOC_PATH`.

See [Bidirectional Markdown transcription](docs/markdown-roundtrip.md) for the normalization rules,
formula invariants, staging workflow, and round-trip test procedure.

## Reliable page-editing workflow

OneNote page HTML is normalized by Microsoft Graph and by OneNote itself. Treat every write as a
round trip, not as a conventional DOM edit:

1. Call `onenote_list_notebooks` and verify the notebook is approved for the requested access.
2. Read the page with `includeIds: true` immediately before building a patch. Generated IDs can
   change after any successful update.
3. Patch only elements and actions supported by Microsoft Graph. In particular, replace an entire
   table instead of attempting to edit a `tr` or `td`.
4. Call `onenote_prepare_patch_page` with `modifyExistingPage`, show its summary, and obtain explicit
   user confirmation. Use `verificationFix` only for defects found while reading back the current
   task's own write; those corrections apply immediately.
5. Apply exactly that prepared token with `userConfirmed: true` only after actual confirmation. If
   the command list changes, prepare a new token and ask again whenever the replacement requires it.
6. Read the page back and verify structure, content, colors, formula objects, and `truncated: false`.

This workflow is enforced by the skill and trusted caller behavior. The MCP server does not have an
independent channel for observing the user's confirmation or the current task boundary.

New-page preparation accepts an optional `parentPageId`. The parent must already belong to the same
approved notebook and target section. After Graph creates the page, the Windows OneNote helper moves
it beneath that parent and verifies the resulting page level.

For a detailed target/action matrix, recovery patterns, MathML guidance, PowerShell tips, and a
verification checklist, see [Patching and verification](docs/patching-and-verification.md).

## Microsoft Graph PATCH constraints

- `append` and `prepend` apply only to `body`, supported `div` elements, `ol`, and `ul`.
- `p`, `li`, and `h1`-`h6` support `replace` and sibling `insert`, but not child append.
- A `table` supports whole-element `replace` and sibling `insert`; it does not support appending
  rows.
- `tr` and `td` do not support update actions. Replacing a row can cause OneNote to move the
  supplied content outside the table as ordinary paragraphs.
- The generic patch schema exposes `delete`, but the OneNote service can reject it with error
  `20122` (`The PATCH action $Delete not supported`). Prefer replacing a removable paragraph with
  an empty same-type element after user confirmation.
- Generated element IDs are ephemeral. Refresh the page with `includeIds: true` after every write
  before preparing another patch.

The authoritative Microsoft documentation is
[Update OneNote page content](https://learn.microsoft.com/en-us/graph/onenote-update-page).

## HTML and formula normalization

- OneNote can rewrite inserted HTML, discard input IDs, split containers, move unsupported table
  fragments, or convert content to ordinary paragraphs.
- Native MathML objects often have no individually targetable generated ID. Patch a nearby
  paragraph or add an explicit canonical correction instead of replacing the page's outer content.
- Microsoft Graph removes MathML from input HTML. The authoring gadget emits unique markers and
  `nativeMathParts`; after the Graph write, the plugin uses OneNote desktop on Windows to convert only
  those markers in the approved target section into editable equation objects.
- OneNote serializes those editable objects as MathML with `display="block"`, including equations
  embedded among prose.
- Use the `border` attribute on `table`; OneNote does not support CSS table borders in input HTML.
- Preserve the page's existing notation and define any newly introduced shorthand explicitly. A
  short authoritative notation block is safer than leaving local conventions implicit.
- After a write, validate MathML arity: `mfrac`, `msub`, and `msup` need two element children;
  `msubsup` needs three.

## Readback checklist

At minimum, verify:

- the page is not truncated;
- the expected headings, comments, and inserted blocks are present exactly once;
- table row counts and list item counts are correct;
- no duplicate content was moved outside its intended container;
- critical formulas and closing delimiters are present;
- requested colors survived normalization;
- existing user comments and unrelated content remain intact;
- every existing MathML node has valid child arity.
