# OneNote patching and verification

This guide records practical behavior observed while editing equation-heavy OneNote pages through
Microsoft Graph. It complements the plugin skill and README.

## Core mental model

A OneNote PATCH is not a browser DOM mutation. Microsoft Graph accepts a constrained change object,
and OneNote then normalizes the supplied HTML. The only reliable completion criterion is a readback
of the saved page.

Use this loop:

1. authorize by listing approved notebooks;
2. read current content with generated IDs;
3. prepare the smallest supported patch with the correct write context;
4. for `modifyExistingPage`, show the summary and obtain confirmation; for `verificationFix`, apply
   immediately without asking;
5. apply the prepared token, passing `userConfirmed: true` only after actual confirmation;
6. read back and validate the saved structure;
7. refresh IDs before any follow-up patch.

## Supported target/action patterns

The table below summarizes the useful Microsoft Graph combinations.

| Target | Replace | Append child | Insert sibling | Practical guidance |
| --- | --- | --- | --- | --- |
| `body` | No | Yes | No | Use for page-level additions only. |
| supported `div` | Depends on nesting | Yes | Depends on nesting | Avoid replacing a large outline to fix one formula. |
| `ol`, `ul` | Yes | Yes | Yes | Append complete `li` elements. |
| `table` | Yes | No | Yes | Reconstruct and replace the complete table. |
| `p`, `li`, `h1`-`h6` | Yes | No | Yes | Best targets for local edits and annotations. |
| `tr`, `td` | No | No | No | Never target them. |

Official reference:
[Update OneNote page content](https://learn.microsoft.com/en-us/graph/onenote-update-page).

### Whole-table replacement

To change a row:

1. read the page with `includeIds: true`;
2. locate the table's generated ID;
3. clone every current row and cell, including existing MathML;
4. remove generated `id` attributes from the replacement HTML;
5. add, remove, or modify the desired rows in memory;
6. prepare one `replace` command targeting the table ID;
7. apply after confirmation for an existing-page modification, or immediately when correcting the
   current task's failed readback;
8. read back and verify the row count and row contents.

Do not use `append` on a table. The API documents child append only for `body`, supported `div`,
`ol`, and `ul`. Do not replace `tr` or `td`; OneNote may move the supplied cells into ordinary
paragraphs outside the table.

## Two-phase write behavior

Every create or patch is prepared before it is applied. Preparation and user confirmation are
separate controls selected through fields supplied by the MCP caller:

- `createPage` has `confirmationRequired: false` and is applied immediately.
- `verificationFix` has `confirmationRequired: false` and is limited to defects found during the
  mandatory readback of a write made in the current task.
- `modifyExistingPage` has `confirmationRequired: true`; apply rejects it unless
  `userConfirmed: true` is supplied after explicit user confirmation.

This is a cooperative policy boundary. The server does not independently authenticate a UI
confirmation or prove that `verificationFix` belongs to the current task. Only trusted MCP callers
that follow the bundled skill policy should connect to the server.

- A token represents one exact command list.
- Tokens expire after ten minutes. Prepare a new token whenever the operation changes.
- If a target ID changes, content changes, or a recovery uses a different action, prepare a new
  token. Obtain new confirmation when that token requires it.
- A failed apply needs a readback. Do not infer atomic rollback or partial success from the error
  alone.

The generic schema accepts a `delete` action, but the OneNote service may return error `20122`,
`The PATCH action $Delete not supported`. A safer removal pattern for a targetable paragraph is a
confirmed `replace` with `<p></p>`, followed by readback.

## Generated IDs

- Request `includeIds: true` for editing.
- Generated IDs can change after any successful PATCH, even for nearby content.
- Input IDs in replacement HTML are discarded.
- Never cache IDs across writes.
- Refresh the page before building a recovery patch.

When a MathML object lacks its own generated ID, find the closest targetable `p`, `li`, heading, or
table. Do not replace an entire page outline unless the user explicitly approved that scope and all
content can be reconstructed safely.

## Equation-heavy pages

### Common normalization behavior

OneNote may:

- strip MathML color attributes while preserving the equation;
- drop a complex formula object or turn it into a line break;
- preserve surrounding prose but rewrite spans and containers;
- concatenate text extracted from matrices, fractions, subscripts, and superscripts;
- discard supplied IDs;
- move unsupported table fragments outside the table.

### Robust formula strategy

Do not send raw MathML through Microsoft Graph; Graph removes it from input HTML. Build formulas with
the authoring gadget, pass `nativeMathParts` to the prepare tool, and let the apply step convert the
unique markers through OneNote desktop inside the approved target section.

Use a readable fallback only when the user requested notation rather than an editable equation:

```html
<p style="font-family:'Cambria Math';color:#0070C0">
  w<sub>opt</sub> = Ṽ<sup>−1</sup>d / (d†Ṽ<sup>−1</sup>d)
</p>
```

Use the intended Unicode symbols rather than ASCII approximations when readable mathematical
notation is required.

### Structural validation

After readback, parse the page as XML and check:

- every `mfrac` has two element children;
- every `msub` and `msup` has two element children;
- every `msubsup` has three element children;
- critical formulas contain the intended closing fences or parentheses;
- the expected number of MathML objects remains plausible after intentional replacements.

Do not rely only on the document's aggregate `InnerText`. Query paragraphs, list items, rows,
headings, and MathML nodes structurally; subscript and matrix serialization can make global text
matching misleading.

## Notation discipline

Equation-heavy pages need an explicit symbol policy. Preserve existing symbols and typography,
avoid assigning one symbol to unrelated quantities, and state any suppressed indices or shorthand
before using them. Do not silently change notation merely because another form is easier to type.

If legacy formulas cannot be targeted safely, insert one authoritative notation block that maps
every legacy alias to the canonical symbol, then use only canonical symbols in subsequent text.

## PowerShell and local MCP tips

- Set input and output encoding to UTF-8 before sending JSON that contains Greek letters, Chinese
  text, or mathematical symbols.
- PowerShell variable names are case-insensitive; `$PID` is reserved, so avoid `$pid` as a local
  variable name.
- Build JSON with `ConvertTo-Json -Depth` instead of manual escaping.
- Parse each JSON-RPC response by `id`; do not assume `structuredContent` exists when the result is
  an error.
- A sandboxed process may be unable to read `%LOCALAPPDATA%\CodexOneNote\policy.json`. Use the MCP
  tool through an approved execution context; never bypass the plugin with direct Graph calls.

## Failure-recovery examples

### A row replacement became a paragraph

1. read back the page and count table rows;
2. locate the moved paragraph and current table ID;
3. reconstruct the entire table with the missing row;
4. replace the whole table;
5. replace the moved paragraph with an empty paragraph if removal is required;
6. prepare with `verificationFix`, apply immediately, and verify again when repairing the current
   task's own failed write; otherwise use `modifyExistingPage` and obtain confirmation.

### Apply returned an error

1. record the Graph error code and message;
2. read the page before deciding whether anything changed;
3. refresh generated IDs;
4. choose a supported target/action combination;
5. prepare a new write and follow its confirmation requirement.

### A formula disappeared

1. compare formula counts and inspect the surrounding targetable paragraph;
2. if an editable formula was requested, retry with the native `display="block"` MathML wrapper;
3. use a Unicode/Cambria Math fallback only when the user requested readable notation rather than an
   editable formula environment;
4. verify that the saved HTML still contains the expected `math` node and valid child arity.

## Final readback checklist

- `truncated` is `false`.
- The page title and intended page ID are unchanged.
- User comments and unrelated content remain present.
- New headings and replies occur exactly once.
- Table rows and list items have the expected counts.
- No content was moved outside its intended container.
- Critical notation and closing delimiters are present.
- Requested colors survived where OneNote supports them.
- MathML arity is valid.
- No duplicate correction paragraphs remain.
