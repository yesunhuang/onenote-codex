import { spawnSync } from "node:child_process";

import { findPandoc, renderMarkdown } from "../build-onenote-markdown.mjs";

const MATH_ELEMENT = /<math\b([^>]*)>([\s\S]*?)<\/math>/gi;
const BLOCK_TAGS = new Set(["p", "li", "td", "th", "h1", "h2", "h3", "h4", "h5", "h6"]);
const NESTED_BLOCK = /<(?:p|div|ol|ul|table|h[1-6])\b/i;

export function convertOneNoteHtmlToMarkdown(html, options = {}) {
  const source = String(html || "");
  if (!source.trim()) throw new Error("OneNote HTML is empty.");
  const normalized = normalizeOneNoteHtmlForMarkdown(source);
  const result = spawnSync(findPandoc(), [
    "--from=html",
    "--to=gfm+tex_math_dollars",
    "--wrap=none",
    "--strip-comments"
  ], {
    input: normalized.html,
    encoding: "utf8",
    maxBuffer: 32 * 1024 * 1024,
    windowsHide: true
  });
  if (result.error) throw new Error(`Unable to run Pandoc: ${result.error.message}`);
  if (result.status !== 0) {
    throw new Error(`Pandoc failed (${result.status}): ${(result.stderr || result.stdout).trim()}`);
  }
  let markdown = normalizeExportedMarkdown(String(result.stdout || ""));
  const flattenedListIndentation = normalized.stats.repairedListOrphans > 0
    && normalized.stats.preformatted === 0;
  if (flattenedListIndentation) markdown = flattenMarkdownIndentation(markdown);
  const markdownMathEnvironments = countMarkdownMath(markdown);
  const recompiled = renderMarkdown(markdown);
  const markdownMath = count(recompiled.html, /<math\b/gi);
  const recompiledListItems = count(recompiled.html, /<li\b/gi);
  if (/<math\b/i.test(markdown) || (normalized.stats.sourceMath && !markdownMath)) {
    throw new Error("Formula fidelity check failed while exporting: MathML was not converted to Markdown math.");
  }
  if (normalized.stats.repairedListOrphans && recompiledListItems !== normalized.stats.listItems) {
    throw new Error(`List fidelity check failed while exporting: expected ${normalized.stats.listItems} items but Markdown recompiles to ${recompiledListItems}.`);
  }
  return {
    title: options.title || undefined,
    markdown,
    stats: {
      ...normalized.stats,
      markdownMath,
      markdownMathEnvironments,
      mergedMarkdownEnvironments: Math.max(0, markdownMathEnvironments - markdownMath),
      mergedMathObjects: Math.max(0, normalized.stats.sourceMath - markdownMath),
      recompiledListItems,
      flattenedListIndentation,
      sourceBytes: Buffer.byteLength(source, "utf8"),
      markdownBytes: Buffer.byteLength(markdown, "utf8"),
      pandocWarnings: String(result.stderr || "").trim()
        ? String(result.stderr).trim().split(/\r?\n/)
        : [],
      recompileWarnings: String(recompiled.warnings || "").trim()
        ? String(recompiled.warnings).trim().split(/\r?\n/)
        : []
    }
  };
}

export function convertNativeOneNoteXmlToMarkdown(pageXml, options = {}) {
  const ordered = nativeOneNoteXmlToHtml(pageXml);
  const converted = convertOneNoteHtmlToMarkdown(ordered.html, options);
  if (options.enforceListFidelity !== false && converted.stats.recompiledListItems !== ordered.stats.listItems) {
    throw new Error(
      `Local-order list fidelity check failed: expected ${ordered.stats.listItems} items but Markdown recompiles to ${converted.stats.recompiledListItems}.`
    );
  }
  if (converted.stats.preformatted) {
    throw new Error("Local-order export created an unexpected preformatted/code block.");
  }
  return {
    ...converted,
    stats: {
      ...converted.stats,
      orderingSource: "localOneNoteXml",
      localOutlines: ordered.stats.outlines,
      localOutlineContainers: ordered.stats.outlineContainers,
      localOutlineElements: ordered.stats.outlineElements,
      localListItems: ordered.stats.listItems
    }
  };
}

export function normalizeOneNoteHtmlForMarkdown(html) {
  let body = String(html).match(/<body\b[^>]*>([\s\S]*?)<\/body>/i)?.[1] || String(html);
  const sourceMath = Array.from(body.matchAll(new RegExp(MATH_ELEMENT.source, "gi")));
  const ranges = collectBlockRanges(body);
  const inferredInlineStarts = new Set();
  let sourceInlineMath = 0;
  let sourceDisplayMath = 0;

  for (const math of sourceMath) {
    const start = math.index;
    const end = start + math[0].length;
    const declared = /\bdisplay\s*=\s*["']([^"']+)["']/i.exec(math[1])?.[1]?.toLowerCase();
    if (declared === "inline") {
      inferredInlineStarts.add(start);
      sourceInlineMath += 1;
      continue;
    }
    const owner = ranges
      .filter((range) => range.contentStart <= start && range.contentEnd >= end)
      .sort((left, right) => (left.contentEnd - left.contentStart) - (right.contentEnd - right.contentStart))[0];
    if (owner && shouldInferInline(body, owner, start, end)) {
      inferredInlineStarts.add(start);
      sourceInlineMath += 1;
    } else {
      sourceDisplayMath += 1;
    }
  }

  body = body.replace(MATH_ELEMENT, (whole, attributes, inner, offset) => {
    const display = inferredInlineStarts.has(offset) ? "inline" : "block";
    const cleanAttributes = String(attributes)
      .replace(/\s+display\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, "")
      .trim();
    return `<math display="${display}"${cleanAttributes ? ` ${cleanAttributes}` : ""}>${inner}</math>`;
  });

  const repairedLists = repairOrphanedListBlocks(body);
  body = repairedLists.html;

  body = body
    .replace(/<!--([\s\S]*?)-->/g, "")
    .replace(/\s+id\s*=\s*(?:"[^"]*"|'[^']*')/gi, "")
    .replace(/\s+data-absolute-enabled\s*=\s*(?:"[^"]*"|'[^']*')/gi, "")
    .replace(/\s+(?:xml:)?lang\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, "")
    .replace(/\uFFFC/g, "")
    .replace(/<\/?div\b[^>]*>/gi, "");
  body = cleanStyleAttributes(body);
  let previous;
  do {
    previous = body;
    body = body.replace(/<span\s*>([\s\S]*?)<\/span>/gi, "$1");
  } while (body !== previous);
  body = body.trim();

  return {
    html: body,
    stats: {
      sourceMath: sourceMath.length,
      sourceInlineMath,
      sourceDisplayMath,
      repairedListOrphans: repairedLists.repairedListOrphans,
      paragraphs: count(body, /<p\b/gi),
      headings: count(body, /<h[1-6]\b/gi),
      listItems: count(body, /<li\b/gi),
      tables: count(body, /<table\b/gi),
      images: count(body, /<img\b/gi),
      links: count(body, /<a\b/gi),
      preformatted: count(body, /<pre\b/gi)
    }
  };
}

export function normalizeExportedMarkdown(markdown) {
  const source = String(markdown).replace(/\r\n?/g, "\n").trim();
  let output = "";
  let cursor = 0;
  for (const match of source.matchAll(/\$\$([\s\S]*?)\$\$/g)) {
    const lineStart = source.lastIndexOf("\n", match.index - 1) + 1;
    const prefix = source.slice(lineStart, match.index);
    const indent = /^[ \t]*$/.test(prefix) ? prefix : "";
    output += source.slice(cursor, indent ? lineStart : match.index);
    const inner = match[1].trim().split("\n").map((line) => (
      indent && line.startsWith(indent) ? line.slice(indent.length) : line
    )).map((line) => `${indent}${line}`).join("\n");
    output += `\n\n${indent}$$\n${inner}\n${indent}$$\n\n`;
    cursor = match.index + match[0].length;
  }
  output += source.slice(cursor);
  return `${output.replace(/[ \t]+$/gm, "").replace(/\n{3,}/g, "\n\n").trim()}\n`;
}

export function countMarkdownMath(markdown) {
  let count = 0;
  let index = 0;
  const source = String(markdown);
  while (index < source.length) {
    if (source.startsWith("$$", index)) {
      const end = source.indexOf("$$", index + 2);
      if (end < 0) break;
      count += 1;
      index = end + 2;
    } else if (source[index] === "$" && source[index - 1] !== "\\") {
      let end = index + 1;
      while (end < source.length) {
        if (source[end] === "$" && source[end - 1] !== "\\") break;
        end += 1;
      }
      if (end >= source.length) break;
      count += 1;
      index = end + 1;
    } else {
      index += 1;
    }
  }
  return count;
}

function flattenMarkdownIndentation(markdown) {
  return String(markdown).replace(/^[ \t]+/gm, "");
}

function collectBlockRanges(html) {
  const stack = [];
  const ranges = [];
  for (const match of html.matchAll(/<\/?([a-z][\w:-]*)\b[^>]*>/gi)) {
    const tag = match[1].toLowerCase();
    if (!BLOCK_TAGS.has(tag)) continue;
    const closing = /^<\//.test(match[0]);
    if (!closing) {
      stack.push({ tag, contentStart: match.index + match[0].length });
      continue;
    }
    const stackIndex = stack.map((item) => item.tag).lastIndexOf(tag);
    if (stackIndex < 0) continue;
    const open = stack[stackIndex];
    stack.splice(stackIndex);
    ranges.push({ ...open, contentEnd: match.index });
  }
  return ranges;
}

function shouldInferInline(html, owner, mathStart, mathEnd) {
  const ownerHtml = html.slice(owner.contentStart, owner.contentEnd);
  if (owner.tag === "li" && NESTED_BLOCK.test(ownerHtml)) return false;
  const before = html.slice(owner.contentStart, mathStart);
  const after = html.slice(mathEnd, owner.contentEnd);
  return Boolean(visibleText(`${before}${after}`));
}

function visibleText(html) {
  return String(html)
    .replace(MATH_ELEMENT, "")
    .replace(/<[^>]+>/g, "")
    .replace(/&(nbsp|#160|#xa0);/gi, " ")
    .replace(/&(?:amp|lt|gt|quot|apos|#39);/gi, "x")
    .replace(/\s+/g, "")
    .trim();
}

function repairOrphanedListBlocks(html) {
  let output = String(html);
  let repairedListOrphans = 0;
  for (let pass = 0; pass < 1000; pass += 1) {
    const ranges = collectListRanges(output)
      .sort((left, right) => (left.end - left.start) - (right.end - right.start));
    let repaired = false;
    for (const range of ranges) {
      const result = splitListAtOrphans(output, range);
      if (!result.repairedListOrphans) continue;
      output = `${output.slice(0, range.start)}${result.html}${output.slice(range.end)}`;
      repairedListOrphans += result.repairedListOrphans;
      repaired = true;
      break;
    }
    if (!repaired) break;
  }

  return { html: output, repairedListOrphans };
}

function collectListRanges(html) {
  const stack = [];
  const ranges = [];
  for (const match of String(html).matchAll(/<\/?(ol|ul)\b[^>]*>/gi)) {
    const tag = match[1].toLowerCase();
    if (!/^<\//.test(match[0])) {
      stack.push({
        tag,
        start: match.index,
        contentStart: match.index + match[0].length,
        opening: match[0]
      });
      continue;
    }
    const stackIndex = stack.map((item) => item.tag).lastIndexOf(tag);
    if (stackIndex < 0) continue;
    const open = stack[stackIndex];
    stack.splice(stackIndex);
    ranges.push({
      ...open,
      contentEnd: match.index,
      end: match.index + match[0].length,
      closing: match[0]
    });
  }
  return ranges;
}

function splitListAtOrphans(html, range) {
  const content = String(html).slice(range.contentStart, range.contentEnd);
  const directItems = [];
  let nestedListDepth = 0;
  let openItem = null;

  for (const match of String(content).matchAll(/<\/?(ol|ul|li)\b[^>]*>/gi)) {
    const tag = match[1].toLowerCase();
    const closing = /^<\//.test(match[0]);
    if (tag === "ol" || tag === "ul") {
      nestedListDepth += closing ? -1 : 1;
      continue;
    }
    if (nestedListDepth !== 0) continue;
    if (!closing) {
      openItem = { openStart: match.index };
      continue;
    }
    if (!openItem) continue;
    directItems.push({
      ...openItem,
      closeStart: match.index,
      closeEnd: match.index + match[0].length
    });
    openItem = null;
  }

  if (!directItems.length) return { html: String(html).slice(range.start, range.end), repairedListOrphans: 0 };

  let output = "";
  const prefix = content.slice(0, directItems[0].openStart);
  output += prefix;
  let repairedListOrphans = 0;
  let segment = "";
  let segmentStartIndex = 0;
  let cursor = directItems[0].openStart;
  for (let index = 0; index < directItems.length; index += 1) {
    const item = directItems[index];
    const nextStart = directItems[index + 1]?.openStart ?? content.length;
    const orphan = content.slice(item.closeEnd, nextStart);
    segment += content.slice(cursor, item.closeEnd);
    if (orphan.replace(/<!--[\s\S]*?-->/g, "").trim()) {
      output += listOpeningForIndex(range.opening, range.tag, segmentStartIndex);
      output += segment;
      output += range.closing;
      output += mergeLegacyAdjacentMath(orphan);
      segment = "";
      segmentStartIndex = index + 1;
      repairedListOrphans += 1;
    } else {
      segment += orphan;
    }
    cursor = nextStart;
  }
  if (segment) {
    output += listOpeningForIndex(range.opening, range.tag, segmentStartIndex);
    output += segment;
    output += range.closing;
  }

  return { html: output, repairedListOrphans };
}

function listOpeningForIndex(opening, tag, itemIndex) {
  if (tag !== "ol" || itemIndex === 0) return opening;
  const declaredStart = Number(/\bstart\s*=\s*["']?(\d+)/i.exec(opening)?.[1] || 1);
  const withoutStart = String(opening)
    .replace(/\s+start\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi, "");
  return withoutStart.replace(/>$/, ` start="${declaredStart + itemIndex}">`);
}

function mergeLegacyAdjacentMath(html) {
  let output = String(html);
  let previous;
  do {
    previous = output;
    output = output.replace(
      /(<math\b[^>]*>)([\s\S]*?)<\/math>\s*<math\b[^>]*>([\s\S]*?)<\/math>/gi,
      (whole, opening, left, right) => {
        if (/<annotation\b[^>]*application\/x-tex/i.test(`${left}${right}`)) return whole;
        return `${opening}${left}${right}</math>`;
      }
    );
  } while (output !== previous);
  return output;
}

function cleanStyleAttributes(html) {
  return String(html).replace(/\s+style\s*=\s*(["'])([\s\S]*?)\1/gi, (whole, quote, style) => {
    const kept = String(style)
      .split(";")
      .map((item) => item.trim())
      .filter(Boolean)
      .filter((item) => !/^(?:font-family\s*:|margin-(?:top|bottom)\s*:|position\s*:|left\s*:|top\s*:|width\s*:)/i.test(item));
    return kept.length ? ` style=${quote}${kept.join(";")}${quote}` : "";
  });
}

function nativeOneNoteXmlToHtml(pageXml) {
  const root = parseXmlTree(String(pageXml || ""));
  const page = findFirstElement(root, "page");
  if (!page) throw new Error("Local OneNote XML does not contain a page element.");
  const unsupported = findElements(page, new Set(["image", "insertedfile", "inkdrawing", "table"]));
  if (unsupported.length) {
    throw new Error(`Local-order export does not yet support OneNote ${unsupported[0].name} elements.`);
  }
  const outlines = findElements(page, new Set(["outline"]))
    .map((outline, index) => ({
      outline,
      index,
      position: outlinePosition(outline)
    }))
    .sort((left, right) => (
      left.position.y - right.position.y
      || left.position.x - right.position.x
      || left.position.z - right.position.z
      || left.index - right.index
    ));
  let outlineElements = 0;
  let listItems = 0;
  let outlineContainers = 0;
  const body = outlines.map(({ outline }) => {
    const containers = elementChildren(outline, "oechildren");
    outlineContainers += containers.length;
    return `<div>${containers.map((container) => {
      const items = elementChildren(container, "oe");
      outlineElements += countOeTree(items);
      listItems += countListItems(items);
      return renderOeSequence(items);
    }).join("")}</div>`;
  }).join("\n");
  return {
    html: `<html><body>${body}</body></html>`,
    stats: { outlines: outlines.length, outlineContainers, outlineElements, listItems }
  };
}

function renderOeSequence(items) {
  let output = "";
  let list = null;
  const closeList = () => {
    if (!list) return;
    output += `</li></${list.tag}>`;
    list = null;
  };

  for (const item of items) {
    const marker = oneNoteListMarker(item);
    if (marker) {
      const sameList = list?.key === marker.key;
      if (!sameList) {
        closeList();
        const start = marker.tag === "ol" && marker.value > 1 ? ` start="${marker.value}"` : "";
        output += `<${marker.tag}${start}><li${marker.value ? ` value="${marker.value}"` : ""}>`;
        list = marker;
      } else {
        output += `</li><li${marker.value ? ` value="${marker.value}"` : ""}>`;
      }
      output += renderOeContents(item, false);
      continue;
    }
    output += renderOeContents(item, true);
  }
  closeList();
  return output;
}

function renderOeContents(item, paragraph) {
  const textNode = elementChildren(item, "t")[0];
  const content = normalizeLocalOneNoteHtml(textNode ? xmlNodeText(textNode) : "");
  const childContainer = elementChildren(item, "oechildren")[0];
  const children = childContainer ? renderOeSequence(elementChildren(childContainer, "oe")) : "";
  // Give list-item lead text its own paragraph. Otherwise a nested continuation
  // makes the enclosing <li> the smallest owner of an inline equation, causing
  // the equation to be misclassified as display math and terminate the list in
  // Markdown before its continuation blocks.
  const rendered = content.trim() ? `<p>${content}</p>` : "";
  return `${rendered}${children}`;
}

function oneNoteListMarker(item) {
  const list = elementChildren(item, "list")[0];
  if (!list) return null;
  const number = elementChildren(list, "number")[0];
  if (number) {
    const value = Number.parseInt(attribute(number, "text") || "1", 10) || 1;
    const sequence = attribute(number, "numberSequence") || "0";
    return { tag: "ol", key: `ol:${sequence}`, value };
  }
  const bullet = elementChildren(list, "bullet")[0];
  if (bullet) return { tag: "ul", key: `ul:${attribute(bullet, "bullet") || "default"}`, value: 0 };
  return null;
}

function normalizeLocalOneNoteHtml(value) {
  return String(value)
    .replace(/<!--\[if mathML\]>([\s\S]*?)<!\[endif\]-->/gi, "$1")
    .replace(/<span(?=(?:style|lang)=)/gi, "<span ")
    .replace(/\uFFFC/g, "")
    .trim();
}

function parseXmlTree(source) {
  const root = { type: "root", name: "#root", children: [] };
  const stack = [root];
  const tokens = String(source).match(/<!\[CDATA\[[\s\S]*?\]\]>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<[^>]+>|[^<]+/g) || [];
  for (const token of tokens) {
    if (token.startsWith("<![CDATA[")) {
      stack.at(-1).children.push({ type: "text", value: token.slice(9, -3), cdata: true });
      continue;
    }
    if (token.startsWith("<!--") || token.startsWith("<?") || /^<![^[]/.test(token)) continue;
    const closing = /^<\s*\//.test(token);
    if (closing) {
      if (stack.length > 1) stack.pop();
      continue;
    }
    const opening = /^<\s*([A-Za-z_][\w:.-]*)([\s\S]*?)>$/.exec(token);
    if (!opening) {
      stack.at(-1).children.push({ type: "text", value: token, cdata: false });
      continue;
    }
    const node = {
      type: "element",
      name: opening[1].toLowerCase().replace(/^one:/, ""),
      attributes: opening[2] || "",
      children: []
    };
    stack.at(-1).children.push(node);
    if (!/\/\s*>$/.test(token)) stack.push(node);
  }
  return root;
}

function xmlNodeText(node) {
  return (node.children || []).map((child) => {
    if (child.type === "text") return child.cdata ? child.value : decodeXmlEntities(child.value);
    return xmlNodeText(child);
  }).join("");
}

function decodeXmlEntities(value) {
  return String(value)
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_, digits) => String.fromCodePoint(Number.parseInt(digits, 16)))
    .replace(/&#(\d+);/g, (_, digits) => String.fromCodePoint(Number.parseInt(digits, 10)))
    .replace(/&amp;/g, "&");
}

function elementChildren(node, name) {
  return (node.children || []).filter((child) => child.type === "element" && child.name === name);
}

function findFirstElement(node, name) {
  if (node.type === "element" && node.name === name) return node;
  for (const child of node.children || []) {
    const found = findFirstElement(child, name);
    if (found) return found;
  }
  return null;
}

function findElements(node, names, output = []) {
  for (const child of node.children || []) {
    if (child.type !== "element") continue;
    if (names.has(child.name)) output.push(child);
    findElements(child, names, output);
  }
  return output;
}

function attribute(node, name) {
  const match = new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, "i").exec(node.attributes || "");
  return decodeXmlEntities(match?.[1] ?? match?.[2] ?? "");
}

function outlinePosition(outline) {
  const position = elementChildren(outline, "position")[0];
  return {
    x: Number(attribute(position || {}, "x")) || 0,
    y: Number(attribute(position || {}, "y")) || 0,
    z: Number(attribute(position || {}, "z")) || 0
  };
}

function countOeTree(items) {
  return items.reduce((total, item) => {
    const childContainer = elementChildren(item, "oechildren")[0];
    const children = childContainer ? elementChildren(childContainer, "oe") : [];
    return total + 1 + countOeTree(children);
  }, 0);
}

function countListItems(items) {
  return items.reduce((total, item) => {
    const childContainer = elementChildren(item, "oechildren")[0];
    const children = childContainer ? elementChildren(childContainer, "oe") : [];
    return total + (oneNoteListMarker(item) ? 1 : 0) + countListItems(children);
  }, 0);
}

function count(value, pattern) {
  return String(value).match(pattern)?.length || 0;
}
