# Rich-content authoring

Use the authoring gadget instead of hand-concatenating HTML whenever a OneNote write contains
formulas, tables, pictures, or hyperlinks. It produces well-formed, escaped input HTML and validates
the MathML structures that are most commonly damaged by manual construction.

Within Codex, call `onenote_build_rich_content` with the same document object shown below. Use the
command-line builder when the document references local picture files.

## Build a payload

Create a JSON document and run:

```powershell
node .\scripts\build-onenote-content.mjs document.json payload.json
```

The output has this shape:

```json
{
  "title": "Optional page title",
  "htmlBody": "<p>...[[ONENOTE_NATIVE_MATH_...]]...</p>",
  "nativeMathParts": [
    {
      "marker": "[[ONENOTE_NATIVE_MATH_...]]",
      "mathml": "<mi>E</mi><mo>=</mo><mi>m</mi><msup><mi>c</mi><mn>2</mn></msup>"
    }
  ],
  "imageParts": [],
  "stats": {
    "math": 1,
    "inlineMath": 0,
    "blockMath": 1,
    "tables": 0,
    "borderedTables": 0,
    "tableRows": 0,
    "images": 0,
    "hyperlinks": 0,
    "mathErrors": []
  }
}
```

Pass `htmlBody`, `nativeMathParts`, and `imageParts` to `onenote_prepare_create_page`, then apply the prepared token
immediately because new pages do not require user confirmation. For a patch, place the generated
HTML in a command's `content`, pass both part arrays, and select the correct write context.
Only `modifyExistingPage` requires confirmation; `verificationFix` is reserved for correcting a defect
found while reading back the current task's own write.

To create a subpage, also pass `parentPageId` to `onenote_prepare_create_page`. The parent is resolved
inside the approved notebook during preparation and must be in the target section. The apply phase
uses OneNote desktop to place the new page after the parent's existing descendants, one level below
the parent, and verifies the hierarchy before reporting success.

One prepared write accepts at most 200 native math parts. The local OneNote conversion timeout scales
with the number of parts, from three to six minutes. For larger pages, use the Markdown builder's
`stagedMathBatches`: apply the initial payload, read back current generated IDs, and replace the
staged blocks in batches of at most 20 commands and 200 native formulas.

For Markdown with TeX formulas, `scripts/build-onenote-markdown.mjs` uses Pandoc's MathML renderer,
rejects any formula Pandoc could not compile, and checks that every source formula has a TeX
alternative in `altText`. It sends Presentation MathML only; passing Pandoc's TeX annotation to
OneNote can trigger a linear fallback that spills equation tails into ordinary text. Every source
formula remains an independent native object, and formulas beyond the write limit are staged by
whole targetable text blocks. The command is:

```powershell
node .\scripts\build-onenote-markdown.mjs source.md payload.json --title "Page title"
```

Set `PANDOC_PATH` when Pandoc is not on `PATH` or installed in its conventional Windows location.
The converter also rewrites Pandoc's `\overset{-}{x}` MathML into an accent macron. Without that
normalization, OneNote can split the barred variable into plain linear text outside the equation
object.

Every marker is wrapped separately and bounded before local conversion. After readback, scan for
native/staged markers and for `Cambria Math` spans outside `<math>`. Never split one semantic equation
across multiple table cells: OneNote can retain object placeholders, widen cells into large visual
gaps, and lose formula fragments. Keep the expression in one marker and one native equation object;
if Office Math still linearizes it, fail verification and repair or simplify that single MathML
object.

Also inspect the local equation layout after native conversion. OneNote can prepend many fallback
`<br>` elements to a formula-only text node while leaving the native equation itself intact. The
serialized fallback may be only a few hundred bytes, yet those breaks create screen-sized vertical
gaps. Treat repeated fallback breaks beyond OneNote's single normal serialization line as
compactable, repair them through the prepared layout-compaction workflow, and verify the maximum
fallback-break count is at most one.
Normalize all formula-only nodes in a single local transaction. Micro-batching full-page OneNote COM
updates repeatedly reserializes untouched equations and can make the spacing defect migrate or grow.

## Inline MathML among prose

An inline equation must be a child of the same paragraph as the text before and after it. The JSON
run model makes that shape unambiguous:

```json
{
  "type": "paragraph",
  "runs": [
    { "text": "Einstein's relation " },
    {
      "mathml": "<mi>E</mi><mo>=</mo><mi>m</mi><msup><mi>c</mi><mn>2</mn></msup>",
      "altText": "E equals m c squared"
    },
    { "text": " relates mass and energy." }
  ]
}
```

The generated Graph input HTML contains a unique marker:

```html
<p>Einstein's relation [[ONENOTE_NATIVE_MATH_...]] relates mass and energy.</p>
```

Graph removes raw MathML from input HTML, so the apply step uses OneNote desktop to locate the marker
inside the approved section and replace it with an editable Office Math object. Saved OneNote HTML
then contains `<math display="block">...</math>` between the surrounding text. OneNote desktop on
Windows is required for formula writes.

Provide only the children of `<math>`. The gadget carries the fragment in `nativeMathParts` and
rejects unbalanced elements or bad fixed-arity constructs including
`mfrac`, `mroot`, `msub`, `msup`, `msubsup`, `munder`, `mover`, and `munderover`.

For a standalone equation, use a block:

```json
{
  "type": "math",
  "mathml": "<mfrac><mi>a</mi><mi>b</mi></mfrac>",
  "altText": "a over b"
}
```

Do not use `<pre>` or ASCII source for a formula that should become a OneNote equation object.

## Tables

Tables are rectangular arrays. Headers are optional; every row must have the same number of cells.
A cell can be plain text or an object with mixed `runs`.

```json
{
  "type": "table",
  "dataId": "symbol-table",
  "headers": ["Symbol", "Meaning"],
  "rows": [
    [
      { "runs": [{ "mathml": "<mi>E</mi>" }] },
      "energy"
    ],
    [
      { "runs": [{ "mathml": "<mi>m</mi>" }] },
      "mass"
    ]
  ]
}
```

The gadget emits complete `table`, `tr`, `td`, and cell `p` elements. It uses the supported
`<table border="1">` input attribute by default; OneNote ignores CSS table-border declarations.
When changing an existing
table, read the page with IDs, reconstruct all old and new rows, and replace the generated table ID.
Microsoft Graph does not support patching `tr` or `td` targets.

## Pictures

For a local file, use a path relative to the JSON document:

```json
{
  "type": "image",
  "file": "figures/setup.png",
  "alt": "Experimental setup",
  "width": 640,
  "dataId": "setup-figure"
}
```

The builder reads the file, creates a named base64 `imageParts` item, and emits an image reference
such as `src="name:image-1"`. The MCP server decodes it and sends a multipart request. Supported
automatic extensions are PNG, JPEG, GIF, BMP, and TIFF. Set `mimeType` explicitly for another
image type. One prepared write accepts at most five image parts and 10 MiB of decoded image data.

For a publicly reachable image, no binary part is needed:

```json
{
  "type": "image",
  "src": "https://example.org/figure.png",
  "alt": "Public figure",
  "width": 480
}
```

Use `"render": true` only when `data-render-src` webpage snapshot behavior is intended. A page that
requires login or cookies cannot be fetched by OneNote's rendering service.

## Hyperlinks

Links are paragraph runs:

```json
{
  "type": "paragraph",
  "runs": [
    { "text": "See " },
    {
      "link": {
        "text": "the derivation",
        "href": "https://example.org/derivation?mode=A&step=2",
        "title": "Full derivation"
      }
    },
    { "text": "." }
  ]
}
```

The builder accepts absolute `http`, `https`, `mailto`, and `onenote` URLs and escapes both label
and attributes. It rejects relative URLs and active schemes such as `javascript:`.

## Other blocks and runs

- `heading`: `level` from 1 through 6, plus `text` or `runs`.
- `list`: `items` as run arrays and optional `ordered: true`.
- Text run: `text`, optionally `bold` or `italic`.
- Paragraph or heading: optional `dataId` and `style`.

A complete example is in [examples/rich-page.json](../examples/rich-page.json).

## Verify the saved page

After applying any prepared write, retrieve the full page with `includeIds: true` and ensure
`truncated` is false. Save the returned HTML and run:

```powershell
node .\scripts\inspect-onenote-content.mjs readback.html
```

Codex can perform the same structural check directly with `onenote_inspect_page_content`.

The command exits with a failure status when it finds invalid MathML arity. Also compare the
reported formula, table-row, image, and hyperlink counts with the intended payload. Counts alone do
not prove visual fidelity, so visually inspect critical formulas and pictures in OneNote.

Microsoft references:

- [Create OneNote pages](https://learn.microsoft.com/en-us/graph/onenote-create-page)
- [Update OneNote page content](https://learn.microsoft.com/en-us/graph/onenote-update-page)
- [Input and output HTML](https://learn.microsoft.com/en-us/graph/onenote-input-output-html)
- [Add images, videos, and files](https://learn.microsoft.com/en-us/graph/onenote-images-files)
