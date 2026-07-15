# Bidirectional Markdown transcription

The plugin uses one conversion core from MCP tools and command-line gadgets, so interactive writes and
local regression tests exercise the same code.

## OneNote to Markdown

`onenote_export_page_markdown` first verifies that the page belongs to an approved notebook and reads
it without truncation. The exporter then:

1. removes the page title wrapper, generated element IDs, absolute positioning, empty margins, and
   OneNote's `Cambria Math` prose styling;
2. infers an equation as inline only when its nearest paragraph, heading, table cell, or simple list
   item contains surrounding prose;
3. asks Pandoc to convert Presentation MathML to TeX and HTML structure to GitHub-flavored Markdown;
4. normalizes display math to explicit `$$` blocks and rejects retained raw MathML.

OneNote can serialize one semantic expression as several adjacent native objects. Pandoc joins those
fragments into one Markdown formula environment. The result therefore reports both `sourceMath` and
`markdownMath`; a lower Markdown count can be correct when all fragments are present in the compiled
expression.

The local equivalent is:

```powershell
node .\scripts\export-onenote-markdown.mjs page.html page.md
```

## Markdown to OneNote

`onenote_prepare_create_page_from_markdown` compiles every `$...$` and `$$...$$` environment through
Pandoc, validates the resulting Presentation MathML, and creates one native editable OneNote equation
per semantic formula. Source TeX is kept as audit-only `altText`; only Presentation MathML is passed
to OneNote so TeX fallback text cannot spill into the page.

When a page contains more than 200 equations, the importer initially writes safe placeholders for
selected text blocks. Apply then repeats this sequence for each batch: read fresh generated element
IDs, replace at most 20 targetable blocks, convert at most 200 equation markers, save, and read again.
No generated ID is reused across writes.

After the final batch, apply verifies all of these invariants before returning success:

- saved native-equation count equals the Markdown formula count;
- no native or staged marker remains;
- MathML arity validation has no errors;
- no `Cambria Math` fallback text remains outside equations;
- formula-only text nodes have at most one normal serialization break and no compactable oversized
  fallback layer remains.

Graph can briefly return the pre-conversion marker page after OneNote desktop has saved native
equations. Final verification polls for consistency before failing. If the client itself is
interrupted and markers genuinely remain, `onenote_prepare_resume_markdown_page` recompiles the same
Markdown, rebinds formulas to those saved markers in document order, retries transient OneNote RPC
failures, and runs the same readback/layout checks.

Parenthesized comma-separated expressions are sent to Office Math with explicit `mfenced` argument
groups. This prevents OneNote from reinterpreting `Cov(XZ, X)` as `Cov(X, ZX)` during native import.

The local payload builder is:

```powershell
node .\scripts\build-onenote-markdown.mjs page.md payload.json --title "Page title"
```

## Round-trip regression test

For a real page, export to Markdown, compile that Markdown with the importer, create a new test page,
and export the test page again. Compare semantic formula counts, absence of raw MathML/markers, and
readback layout metrics rather than generated HTML IDs or OneNote's object-fragment count.

Run the synthetic regression suite with:

```powershell
node .\scripts\test-markdown-roundtrip.mjs
```
