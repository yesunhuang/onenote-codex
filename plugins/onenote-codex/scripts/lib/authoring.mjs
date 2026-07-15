import crypto from "node:crypto";

const MATHML_NAMESPACE = "http://www.w3.org/1998/Math/MathML";
const NATIVE_MATH_MARKER = /^\[\[ONENOTE_NATIVE_MATH_([0-9a-f-]{36})\]\]$/i;
const MAX_NATIVE_MATH_PARTS = 200;

const MATHML_ELEMENTS = new Set([
  "annotation", "maction", "math", "menclose", "merror", "mfenced", "mfrac", "mglyph",
  "mi", "mlabeledtr", "mmultiscripts", "mn", "mo", "mover", "mpadded", "mphantom",
  "mprescripts", "mroot", "mrow", "ms", "mspace", "msqrt", "mstyle", "msub", "msubsup",
  "msup", "mtable", "mtd", "mtext", "mtr", "munder", "munderover", "none", "semantics"
]);

const FIXED_ARITY = new Map([
  ["mfrac", 2],
  ["mroot", 2],
  ["msub", 2],
  ["msup", 2],
  ["msubsup", 3],
  ["munder", 2],
  ["mover", 2],
  ["munderover", 3]
]);

export function escapeText(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;");
}

export function escapeAttribute(value) {
  return escapeText(value).replaceAll('"', "&quot;").replaceAll("'", "&#39;");
}

export function mathml(fragment, options = {}) {
  // OneNote serializes native equation objects as display="block", including
  // equations embedded among surrounding text. Graph drops display="inline"
  // MathML instead of creating a native equation object.
  const display = "block";
  const body = String(fragment || "").trim();
  if (!body) throw new Error("MathML content cannot be empty.");
  if (/<\s*math\b/i.test(body)) {
    throw new Error("Pass only the children of <math>; the builder adds the <math> wrapper.");
  }
  validateMathmlFragment(body);
  const alt = options.altText ? ` alttext="${escapeAttribute(options.altText)}"` : "";
  return `<math xmlns="${MATHML_NAMESPACE}" display="${display}"${alt}>${body}</math>`;
}

export function renderRuns(runs, context) {
  const values = Array.isArray(runs) ? runs : [runs];
  return values.map((run) => renderRun(run, context)).join("");
}

export function paragraph(runs, options = {}, context) {
  const attrs = elementAttributes(options);
  return `<p${attrs}>${renderRuns(runs, context)}</p>`;
}

export function hyperlink(label, href, options = {}) {
  const url = safeUrl(href, ["http:", "https:", "mailto:", "onenote:"]);
  const title = options.title ? ` title="${escapeAttribute(options.title)}"` : "";
  return `<a href="${escapeAttribute(url)}"${title}>${escapeText(label)}</a>`;
}

export function image(options = {}) {
  const source = String(options.src || "");
  if (!source.startsWith("name:")) {
    safeUrl(source, ["http:", "https:"]);
  } else if (!/^name:[A-Za-z0-9][A-Za-z0-9._-]{0,63}$/.test(source)) {
    throw new Error(`Invalid named image source: ${source}`);
  }
  const attribute = options.render ? "data-render-src" : "src";
  const attrs = [
    `${attribute}="${escapeAttribute(source)}"`,
    `alt="${escapeAttribute(options.alt || "")}"`
  ];
  for (const dimension of ["width", "height"]) {
    if (options[dimension] !== undefined) {
      const value = Number(options[dimension]);
      if (!Number.isInteger(value) || value < 1 || value > 10000) {
        throw new Error(`${dimension} must be an integer from 1 through 10000.`);
      }
      attrs.push(`${dimension}="${value}"`);
    }
  }
  if (options.dataId) attrs.push(`data-id="${escapeAttribute(options.dataId)}"`);
  return `<img ${attrs.join(" ")} />`;
}

export function table(headers, rows, options = {}, context) {
  const normalizedHeaders = headers === undefined ? [] : headers;
  if (!Array.isArray(normalizedHeaders) || !Array.isArray(rows) || rows.length === 0) {
    throw new Error("A table needs an array of rows and at least one row.");
  }
  const allRows = normalizedHeaders.length ? [normalizedHeaders, ...rows] : rows;
  const columns = allRows[0].length;
  if (!columns || allRows.some((row) => !Array.isArray(row) || row.length !== columns)) {
    throw new Error("Every table row must have the same non-zero number of cells.");
  }
  const border = options.border === undefined ? 1 : Number(options.border);
  if (!Number.isInteger(border) || border < 0 || border > 10) {
    throw new Error("Table border must be an integer from 0 through 10.");
  }
  const tableAttrs = [
    `border="${border}"`,
    options.dataId ? `data-id="${escapeAttribute(options.dataId)}"` : ""
  ].filter(Boolean).join(" ");
  const rendered = allRows.map((row, rowIndex) => {
    const cells = row.map((cell) => {
      const content = renderCell(cell, context);
      const bold = normalizedHeaders.length && rowIndex === 0;
      return `<td><p>${bold ? `<b>${content}</b>` : content}</p></td>`;
    }).join("");
    return `<tr>${cells}</tr>`;
  }).join("");
  return `<table ${tableAttrs}>${rendered}</table>`;
}

export function buildRichContent(document) {
  if (!document || typeof document !== "object" || !Array.isArray(document.blocks)) {
    throw new Error("The document must contain a blocks array.");
  }
  const context = { nativeMathParts: [] };
  const htmlBody = document.blocks.map((block) => renderBlock(block, context)).join("\n");
  const stats = inspectSavedHtml(htmlBody);
  return {
    title: document.title ? String(document.title) : undefined,
    htmlBody,
    nativeMathParts: context.nativeMathParts,
    stats
  };
}

export function inspectSavedHtml(html) {
  const source = String(html || "");
  const mathMatches = Array.from(source.matchAll(/<math\b[^>]*>([\s\S]*?)<\/math>/gi));
  const nativeMathMarkers = count(source, /\[\[ONENOTE_NATIVE_MATH_[0-9a-f-]{36}\]\]/gi);
  const mathErrors = [];
  mathMatches.forEach((match, index) => {
    try {
      validateMathmlFragment(match[1]);
    } catch (error) {
      mathErrors.push({ index, message: error.message });
    }
  });
  const formulaFallbackSpans = Array.from(source.matchAll(/<span\b[^>]*font-family\s*:\s*['"]?Cambria Math['"]?[^>]*>([\s\S]*?)<\/span>/gi))
    .filter((match) => (
      !/\[\[ONENOTE_NATIVE_MATH_[0-9a-f-]{36}\]\]/i.test(match[1])
      && !/<math\b/i.test(match[1])
      && match[1]
        .replace(/<[^>]+>/g, "")
        .replace(/&(?:nbsp|#160|#x0*a0|#8203|#x0*200b);/gi, "")
        .replace(/[\s\u00a0\u200b\uFFFC]/g, "")
        .length > 0
    ));
  formulaFallbackSpans.forEach((_, index) => {
    mathErrors.push({ index, message: "Cambria Math fallback text remained outside a native equation." });
  });
  const splitFormulaTables = Array.from(source.matchAll(/<table\b[^>]*>([\s\S]*?)<\/table>/gi)).filter((match) => {
    const tableHtml = match[0];
    const cells = count(tableHtml, /<td\b/gi);
    const equations = count(tableHtml, /<math\b/gi);
    const placeholders = count(tableHtml, /\uFFFC|&#65532;|&#xFFFC;/gi);
    return cells > 1 && equations > 0 && placeholders > 0;
  });
  splitFormulaTables.forEach((_, index) => {
    mathErrors.push({ index, message: "A native equation was split across a multi-cell table with unresolved object placeholders." });
  });
  return {
    math: mathMatches.length + nativeMathMarkers,
    inlineMath: count(source, /<math\b[^>]*display=["']inline["']/gi),
    blockMath: count(source, /<math\b[^>]*display=["']block["']/gi) + nativeMathMarkers,
    tables: count(source, /<table\b/gi),
    borderedTables: countBorderedTables(source),
    tableRows: count(source, /<tr\b/gi),
    images: count(source, /<img\b/gi),
    hyperlinks: count(source, /<a\b[^>]*href=/gi),
    formulaFallbackSpans: formulaFallbackSpans.length,
    splitFormulaTables: splitFormulaTables.length,
    mathErrors
  };
}

export function validateNativeMathParts(parts, htmlFragments = [], options = {}) {
  if (parts === undefined || parts === null) parts = [];
  if (!Array.isArray(parts) || parts.length > MAX_NATIVE_MATH_PARTS) {
    throw new Error(`nativeMathParts must be an array with at most ${MAX_NATIVE_MATH_PARTS} items.`);
  }
  const html = htmlFragments.map(String).join("\n");
  if (!options.allowExistingMath && /<\s*math\b/i.test(html)) {
    throw new Error("Raw MathML cannot be sent through Graph. Use nativeMathParts from onenote_build_rich_content.");
  }
  const splitEquationGrid = Array.from(html.matchAll(/<table\b(?<attrs>[^>]*)>(?<body>[\s\S]*?)<\/table>/gi)).find((match) => {
    const attrs = match.groups?.attrs || "";
    const body = match.groups?.body || "";
    const borderless = /\bborder\s*=\s*["']?0\b/i.test(attrs) || /\bborder\s*:\s*0/i.test(attrs);
    return borderless
      && count(body, /<tr\b/gi) === 1
      && count(body, /<td\b/gi) > 1
      && count(body, /\[\[ONENOTE_NATIVE_MATH_[0-9a-f-]{36}\]\]/gi) > 1;
  });
  if (splitEquationGrid) {
    throw new Error("Do not split one native equation across multiple cells in a borderless one-row table.");
  }
  const seen = new Set();
  const normalized = parts.map((part) => {
    if (!part || typeof part !== "object") throw new Error("Each native math part must be an object.");
    const marker = String(part.marker || "");
    if (!NATIVE_MATH_MARKER.test(marker) || seen.has(marker)) {
      throw new Error(`Invalid or duplicate native math marker: ${marker || "(empty)"}`);
    }
    seen.add(marker);
    const fragment = String(part.mathml || "").trim();
    validateMathmlFragment(fragment);
    const compactFragment = normalizeNativeMathml(fragment.replace(/>\s+</g, "><"));
    const rootedFragment = /^<mrow(?:\s[^>]*)?>[\s\S]*<\/mrow>$/.test(compactFragment)
      ? compactFragment
      : `<mrow>${compactFragment}</mrow>`;
    const occurrences = html.split(marker).length - 1;
    if (occurrences !== 1) {
      throw new Error(`Native math marker must occur exactly once in HTML: ${marker}`);
    }
    return {
      marker,
      // OneNote is more reliable when a native equation has one explicit root
      // row. Without it, long fragments with several top-level operators can
      // be normalized into a native prefix followed by plain linear text.
      mathml: `<math xmlns="${MATHML_NAMESPACE}">${rootedFragment}</math>`,
      altText: part.altText ? String(part.altText) : undefined
    };
  });
  const markerCount = count(html, /\[\[ONENOTE_NATIVE_MATH_[0-9a-f-]{36}\]\]/gi);
  if (markerCount !== normalized.length) {
    throw new Error("HTML contains a native math marker without a matching nativeMathParts item.");
  }
  return normalized;
}

export function validateMathmlFragment(fragment) {
  const source = String(fragment || "");
  if (/<!|<\?|\bon[a-z]+\s*=|\b(?:href|src)\s*=/i.test(source)) {
    throw new Error("MathML contains a forbidden declaration or active attribute.");
  }
  const root = { name: "#root", children: [] };
  const stack = [root];
  const tagPattern = /<\s*(\/?)\s*([A-Za-z][\w:.-]*)([^>]*)>/g;
  let match;
  while ((match = tagPattern.exec(source))) {
    const closing = Boolean(match[1]);
    const name = match[2].toLowerCase().replace(/^m:/, "");
    const suffix = match[3] || "";
    if (!MATHML_ELEMENTS.has(name) || name === "math") {
      throw new Error(`Unsupported MathML element: ${name}`);
    }
    if (closing) {
      if (stack.length === 1 || stack.at(-1).name !== name) {
        throw new Error(`Unbalanced MathML closing tag: ${name}`);
      }
      stack.pop();
      continue;
    }
    const node = { name, children: [] };
    stack.at(-1).children.push(node);
    if (!/\/\s*$/.test(suffix)) stack.push(node);
  }
  if (stack.length !== 1) {
    throw new Error(`Unclosed MathML element: ${stack.at(-1).name}`);
  }
  if (root.children.length === 0) {
    throw new Error("MathML must contain at least one element.");
  }
  walkMath(root, (node) => {
    const expected = FIXED_ARITY.get(node.name);
    if (expected !== undefined && node.children.length !== expected) {
      throw new Error(`${node.name} needs ${expected} element children; found ${node.children.length}.`);
    }
  });
  return true;
}

export function normalizeNativeMathml(fragment) {
  const root = parseMathmlTree(String(fragment));
  transformParenthesizedArguments(root);
  return root.children.map(serializeMathNode).join("");
}

function renderRun(run, context) {
  if (run === null || run === undefined) return "";
  if (typeof run === "string" || typeof run === "number") return escapeText(run);
  if (run.text !== undefined) {
    let value = escapeText(run.text);
    if (run.bold) value = `<b>${value}</b>`;
    if (run.italic) value = `<i>${value}</i>`;
    return value;
  }
  if (run.mathml !== undefined) {
    if (!context?.nativeMathParts) {
      return mathml(run.mathml, { display: "block", altText: run.altText });
    }
    const fragment = String(run.mathml || "").trim();
    validateMathmlFragment(fragment);
    const marker = `[[ONENOTE_NATIVE_MATH_${crypto.randomUUID()}]]`;
    context.nativeMathParts.push({ marker, mathml: fragment, altText: run.altText });
    // Keep the marker in its own OneNote text node. If a marker shares a text
    // node with prose, OneNote's MathML importer can absorb following words
    // into the equation or emit the tail of the equation as linear text.
    return `<span style="font-family:'Cambria Math'">&#8203;${marker}&#8203;</span>`;
  }
  if (run.link) {
    return hyperlink(run.link.text, run.link.href, run.link);
  }
  throw new Error(`Unsupported paragraph run: ${JSON.stringify(run)}`);
}

function renderCell(cell, context) {
  if (cell && typeof cell === "object" && !Array.isArray(cell) && cell.runs) {
    return renderRuns(cell.runs, context);
  }
  return renderRuns(cell, context);
}

function renderBlock(block, context) {
  if (!block || typeof block !== "object") throw new Error("Every block must be an object.");
  switch (block.type) {
    case "paragraph": return paragraph(block.runs ?? block.text ?? "", block, context);
    case "heading": {
      const level = Math.min(Math.max(Number(block.level) || 2, 1), 6);
      return `<h${level}${elementAttributes(block)}>${renderRuns(block.runs ?? block.text ?? "", context)}</h${level}>`;
    }
    case "math": return renderRun({ mathml: block.mathml, altText: block.altText }, context);
    case "table": return table(block.headers, block.rows, block, context);
    case "image": return image(block);
    case "list": {
      const tag = block.ordered ? "ol" : "ul";
      if (!Array.isArray(block.items) || block.items.length === 0) throw new Error("A list needs items.");
      return `<${tag}>${block.items.map((item) => `<li>${renderRuns(item, context)}</li>`).join("")}</${tag}>`;
    }
    default: throw new Error(`Unsupported block type: ${block.type}`);
  }
}

function elementAttributes(options) {
  const attrs = [];
  if (options.dataId) attrs.push(`data-id="${escapeAttribute(options.dataId)}"`);
  if (options.style) attrs.push(`style="${escapeAttribute(options.style)}"`);
  return attrs.length ? ` ${attrs.join(" ")}` : "";
}

function safeUrl(value, protocols) {
  const source = String(value || "").trim();
  let url;
  try {
    url = new URL(source);
  } catch {
    throw new Error(`URL must be absolute: ${source || "(empty)"}`);
  }
  if (!protocols.includes(url.protocol)) throw new Error(`Unsupported URL protocol: ${url.protocol}`);
  return source;
}

function walkMath(node, visitor) {
  for (const child of node.children || []) {
    visitor(child);
    walkMath(child, visitor);
  }
}

function parseMathmlTree(source) {
  const root = { type: "root", children: [] };
  const stack = [root];
  for (const match of source.matchAll(/<[^>]+>|[^<]+/g)) {
    const token = match[0];
    const closing = /^<\s*\//.test(token);
    if (closing) {
      if (stack.length > 1) stack.pop();
      continue;
    }
    const opening = /^<\s*([A-Za-z][\w:.-]*)\b/.exec(token);
    if (!opening) {
      stack.at(-1).children.push({ type: "text", value: token });
      continue;
    }
    const name = opening[1].toLowerCase().replace(/^m:/, "");
    const selfClosing = /\/\s*>$/.test(token);
    const node = {
      type: "element",
      name,
      open: token,
      close: `</${opening[1]}>`,
      children: []
    };
    stack.at(-1).children.push(node);
    if (!selfClosing) stack.push(node);
  }
  return root;
}

function transformParenthesizedArguments(node) {
  for (const child of node.children || []) transformParenthesizedArguments(child);
  if (node.name !== "mrow") return;
  const significant = node.children.filter((child) => child.type !== "text" || child.value.trim());
  if (significant.length < 5 || !isOperator(significant[0], "(") || !isOperator(significant.at(-1), ")")) return;
  const inner = significant.slice(1, -1);
  const groups = [];
  let group = [];
  for (const child of inner) {
    if (isOperator(child, ",")) {
      if (!group.length) return;
      groups.push(group);
      group = [];
    } else {
      group.push(child);
    }
  }
  if (!groups.length || !group.length) return;
  groups.push(group);
  const groupedArguments = groups.map((children) => ({
    type: "element",
    name: "mrow",
    open: "<mrow>",
    close: "</mrow>",
    // OneNote's MathML importer can otherwise use the final implicit factor
    // of the first argument as the start of the second argument. Make implicit
    // multiplication explicit (but invisible) before handing the expression
    // to OneNote so comma boundaries survive the MathML -> OMML conversion.
    children: insertInvisibleMultiplication(children)
  }));
  // OneNote's mfenced importer can rotate the final factor of argument 1 into
  // argument 2. Keep literal delimiters and make every argument an explicit
  // row instead of relying on mfenced's implicit child separation.
  node.children = [significant[0]];
  groupedArguments.forEach((argument, index) => {
    if (index) {
      node.children.push({
        type: "element",
        name: "mo",
        open: "<mo>",
        close: "</mo>",
        children: [{ type: "text", value: "," }]
      });
    }
    node.children.push(argument);
  });
  node.children.push(significant.at(-1));
}

function insertInvisibleMultiplication(children) {
  const result = [];
  for (const child of children) {
    const previous = result.at(-1);
    if (isMathOperand(previous) && isMathOperand(child)) {
      result.push({
        type: "element",
        name: "mo",
        open: "<mo>",
        close: "</mo>",
        children: [{ type: "text", value: "&#x2062;" }]
      });
    }
    result.push(child);
  }
  return result;
}

function isMathOperand(node) {
  return node?.type === "element" && node.name !== "mo" && node.name !== "mspace";
}

function isOperator(node, value) {
  return node?.name === "mo" && node.children?.map((child) => child.value || "").join("").trim() === value;
}

function serializeMathNode(node) {
  if (node.type === "text") return node.value;
  const children = (node.children || []).map(serializeMathNode).join("");
  return `${node.open || ""}${children}${node.close || ""}`;
}

function count(source, pattern) {
  return Array.from(source.matchAll(pattern)).length;
}

function countBorderedTables(source) {
  return Array.from(source.matchAll(/<table\b[^>]*>/gi)).filter(([tag]) => {
    if (/\bborder=["'][1-9][0-9]*["']/i.test(tag)) return true;
    const style = tag.match(/\bstyle=["']([^"']*)["']/i)?.[1] || "";
    const border = style.match(/(?:^|;)\s*border\s*:\s*([^;]+)/i)?.[1]?.trim() || "";
    return Boolean(border) && !/^0(?:px)?(?:\s|$)/i.test(border);
  }).length;
}
