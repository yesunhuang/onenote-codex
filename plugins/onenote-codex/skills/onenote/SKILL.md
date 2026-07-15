---
name: "onenote"
description: "Use OneNote through the local OneNote Codex MCP server. Read and edit only user-approved notebooks, never denied or unconfigured notebooks."
---

# OneNote Codex

Use the `onenote` MCP tools for Microsoft OneNote access.

## Privacy Rules

- Treat the notebook access policy as authoritative.
- Use `onenote_list_notebooks` before reading or editing.
- Do not infer, request, or reveal denied notebook names.
- Do not ask for direct Microsoft Graph calls that bypass this MCP server.
- Never use a notebook ID unless it appears in `onenote_list_notebooks` or was explicitly provided by the user for configuration.

## Read Before Editing

- Read the target page with `includeIds: true` immediately before preparing a patch.
- Treat Microsoft-generated IDs as ephemeral. After every successful mutation, read the page again
  before preparing another patch; do not reuse old IDs.
- Use a sufficiently large `maxBytes` and check `truncated`. Never audit or patch a truncated page as
  if it were complete.
- Preserve unrelated user content and comments. Work against the smallest targetable elements.

## Writes

All writes use prepared tokens, but user confirmation depends on the write context:

1. Call `onenote_prepare_create_page` or `onenote_prepare_patch_page`.
2. For a new page, apply the token immediately without asking the user. New-page preparation returns
   `confirmationRequired: false`.
   - To create it as a subpage, pass `parentPageId`; the parent must be in the same approved section.
3. For a defect found during the mandatory readback of a write made in the current task, prepare the
   smallest corrective patch with `writeContext: "verificationFix"` and apply it immediately. Do not
   use this context for pre-existing content or user-authored changes.
4. For every other patch, use `writeContext: "modifyExistingPage"`, show the returned summary, and ask
   for explicit confirmation. Apply it with `userConfirmed: true` only after confirmation.

The MCP server relies on the caller to classify `writeContext` and report `userConfirmed`; these
fields are not independent proof of a UI confirmation or task boundary. Follow this policy exactly
and connect the server only to trusted local MCP clients.

Prepared tokens are tied to the exact command list and expire. If commands, targets, actions, or
content change, call the prepare tool again. Obtain fresh confirmation whenever the replacement token
has `confirmationRequired: true`. Never mark `userConfirmed: true` without actual user confirmation.

## Microsoft Graph Patch Rules

- `body`, supported `div` elements, `ol`, and `ul` can receive appended or prepended children.
- `p`, `li`, and `h1`-`h6` can be replaced or used as sibling insertion targets.
- A `table` must be replaced as a whole. Do not append rows to a table.
- Never target `tr` or `td`; Microsoft Graph does not support updating them. To change rows, read the
  current table, preserve all existing rows, construct the complete replacement table, and replace
  the generated table ID.
- Treat `delete` as unreliable for OneNote page content. The service can reject it with error 20122.
  Prefer `replace` with an empty same-type element when removal is necessary and the user confirmed
  that exact replacement.
- Input `id` attributes are discarded. Use generated IDs returned by `includeIds: true` rather than
  inventing IDs.

## HTML and MathML

- For a complete OneNote-to-Markdown transcription, use `onenote_export_page_markdown`. It enforces
  an untruncated approved-page read, removes generated layout IDs, infers inline math from prose
  context, and returns TeX math environments plus source/output formula statistics. Treat adjacent
  OneNote math objects merged into one Markdown environment as one repaired semantic formula, not as
  data loss, when the returned Markdown recompiles without warnings.
- To create a new page from Markdown, prefer `onenote_prepare_create_page_from_markdown` over manually
  relaying a conversion payload. Apply its confirmation-free token immediately. It handles the
  200-equation staging limit, refreshes generated IDs between batches, places an optional subpage,
  compacts native-equation fallback spacing, and rejects any marker, malformed equation, formula-count
  mismatch, or oversized fallback layer found during final readback.
- Use `onenote_convert_markdown` when the user wants the OneNote payload without a write, or when
  inspecting conversion statistics. The standalone equivalents are
  `../../scripts/build-onenote-markdown.mjs` and `../../scripts/export-onenote-markdown.mjs`.
- If a Markdown-page apply is interrupted after Graph created the page, read it before retrying. When
  native markers remain, use `onenote_prepare_resume_markdown_page` with the exact same Markdown.
  The recovery tool binds formulas to saved markers in document order and obeys the same
  `modifyExistingPage` / `verificationFix` confirmation rules. Do not create another page merely to
  retry an interrupted conversion.
- Prefer `onenote_build_rich_content` for any page containing formulas, tables, public pictures, or
  hyperlinks. For a local picture file, use `../../scripts/build-onenote-content.mjs`. Both escape
  prose/attributes, validate MathML arity, and return fields ready for a prepare tool. Read
  `../../docs/rich-content-authoring.md` when using this workflow.
- For formula-heavy Markdown, the importer rejects malformed TeX, keeps each semantic formula
  independent, stores source TeX in `altText`, sends Presentation MathML only, and emits staged
  text-block batches when the page exceeds the 200-object write limit.
- Pass both `htmlBody` and `nativeMathParts` returned by the gadget to the prepare tool. The HTML uses
  unique text markers because Microsoft Graph removes MathML from input HTML. During apply, the plugin
  syncs only the approved target section through OneNote desktop and converts those markers to native
  editable equation objects. Apply also inspects formula-only text nodes and compacts any oversized
  fallback layer before returning.
- Put an inline semantic formula in the same paragraph run list as its surrounding prose. Saved
  OneNote HTML serializes the resulting object as `<math display="block">` even though it remains
  embedded between the surrounding text.
- In mandatory readback, reject retained native/staged markers, TeX commands, linear equation glyphs,
  or `Cambria Math` spans outside `<math>`. Never split one semantic equation across multiple table
  cells: OneNote can retain object placeholders, widen the cells into large visual gaps, and lose
  formula fragments. Keep the expression in one marker and one native equation object; if Office Math
  still linearizes it, treat the write as failed and repair or simplify that single MathML object.
- Pass only the children of `<math>` to the authoring gadget. Do not use raw `<math>` in `htmlBody`,
  `<pre>`, or plain Unicode when the user requested an editable formula object. Native equations
  require OneNote desktop on Windows.
- For a local image, use an image block with `file`; pass the generated `imageParts` array together
  with `htmlBody` or patch `commands`. For a public image, use an absolute HTTPS `src`.
- Build tables as complete `table` / `tr` / `td` structures. Use the `border` attribute on `table`;
  OneNote ignores CSS `border` declarations in table input HTML. Cells should contain a `p`.
- Build hyperlinks with absolute `http`, `https`, `mailto`, or `onenote` URLs. Never interpolate a
  raw label or URL into HTML; use the gadget so they are escaped.
- Expect OneNote to normalize HTML. Unsupported row edits can become paragraphs outside the table;
  containers may be split; formatting may be rewritten.
- Native MathML may not have an individually targetable ID. Do not replace a large outer `div` merely
  to change one formula. Prefer a nearby targetable paragraph or an explicit canonical correction.
- If the user requested a formula environment, a Unicode lookalike is not a successful fallback.
  Treat any leftover marker or missing saved `math` node as a failed write and use `verificationFix`
  without asking for confirmation.
- Preserve the user's notation exactly. Use requested Unicode symbols instead of ASCII
  approximations, and declare any shorthand introduced during a rewrite.

## Verify Every Applied Write

After `onenote_apply_prepared_write`, read the page back and verify all of the following:

- `truncated` is false;
- expected blocks occur exactly once;
- table/list counts are correct and no content moved outside its container;
- user comments and unrelated content remain present;
- requested colors and critical formulas survived normalization;
- closing delimiters are present;
- each `mfrac`, `msub`, and `msup` has two element children and each `msubsup` has three.

For rich pages, call `onenote_inspect_page_content`; the standalone equivalent is
`../../scripts/inspect-onenote-content.mjs`. Treat any reported `mathErrors` as a failed verification even
if the apply call returned success.

For a native-equation spacing defect, call `onenote_inspect_local_math_layout`. A nonzero
`compactableFormulaOnlyMathTextNodes` count means OneNote retained an oversized fallback layer. This
includes formula-only nodes with repeated fallback `<br>` lines beyond OneNote's single normal
serialization line, even when the serialized fallback is too short to trigger a byte-size heuristic;
`maxFormulaFallbackBreaks` and `totalFormulaFallbackBreaks` quantify that visual-height defect. Repair
an existing page through `onenote_prepare_compact_math_layout` and `onenote_apply_prepared_write`; this
is an existing-page modification and requires the user's explicit confirmation. Verify that the count
returns to zero, `maxFormulaFallbackBreaks` is at most one, and `nativeMathMarkers` is zero.
The compactor normalizes every formula-only node in one full-page transaction; do not micro-batch
local COM updates because each transaction can add another fallback line to untouched formulas.

If an apply call fails, do a readback before retrying. Do not assume either partial success or full
rollback. Diagnose the supported target/action combination and prepare a new command list. Ask again
only when the new token says confirmation is required.

If the user asks to edit a notebook that is not in the write allowlist, explain that the local OneNote policy blocks it.
