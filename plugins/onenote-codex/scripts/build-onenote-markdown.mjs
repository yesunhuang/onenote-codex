import crypto from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

import { normalizeNativeMathml, validateMathmlFragment } from "./lib/authoring.mjs";

const DEFAULT_MAX_NATIVE_MATH = 200;
const MATH_ELEMENT = /<math\b([^>]*)>([\s\S]*?)<\/math>/gi;
const TEXT_BLOCK = /<(h[1-6]|p|li)(\b[^>]*)>([\s\S]*?)<\/\1>/gi;
const NATIVE_MARKER = /\[\[ONENOTE_NATIVE_MATH_[0-9a-f-]{36}\]\]/gi;

function usage() {
  return "Usage: node build-onenote-markdown.mjs <input.md> <output.json> [--title Page title] [--max-native-math 200]";
}

function parseArgs(argv) {
  const positional = [];
  let maxNativeMath = DEFAULT_MAX_NATIVE_MATH;
  let title;
  for (let index = 0; index < argv.length; index += 1) {
    const value = argv[index];
    if (value === "--max-native-math") {
      maxNativeMath = Number(argv[index + 1]);
      index += 1;
    } else if (value === "--title") {
      title = argv[index + 1];
      index += 1;
    } else {
      positional.push(value);
    }
  }
  if (positional.length !== 2 || !Number.isInteger(maxNativeMath) || maxNativeMath < 1) {
    throw new Error(usage());
  }
  return { inputPath: path.resolve(positional[0]), outputPath: path.resolve(positional[1]), maxNativeMath, title };
}

export function findPandoc() {
  if (process.env.PANDOC_PATH) return process.env.PANDOC_PATH;
  if (process.platform === "win32") {
    const conventional = "C:\\Program Files\\Pandoc\\pandoc.exe";
    if (fs.existsSync(conventional)) return conventional;
  }
  return "pandoc";
}

export function renderMarkdown(markdown) {
  const result = spawnSync(findPandoc(), [
    "--from=gfm+tex_math_dollars",
    "--to=html5",
    "--mathml",
    "--wrap=none"
  ], {
    input: markdown,
    encoding: "utf8",
    maxBuffer: 16 * 1024 * 1024,
    windowsHide: true
  });
  if (result.error) {
    throw new Error(`Unable to run Pandoc: ${result.error.message}`);
  }
  if (result.status !== 0) {
    throw new Error(`Pandoc failed (${result.status}): ${(result.stderr || result.stdout).trim()}`);
  }
  const warnings = String(result.stderr || "").trim();
  if (/Could not convert TeX math/i.test(warnings)) {
    throw new Error(`Pandoc left malformed TeX uncompiled:\n${warnings}`);
  }
  const normalized = normalizeMathmlForOneNote(String(result.stdout || ""));
  return { html: normalized.html, warnings, normalization: normalized.stats };
}

function normalizeMathmlForOneNote(html) {
  let oversetBars = 0;
  let normalizedSlashes = 0;
  let normalizedParentheses = 0;
  let normalized = String(html).replace(/<mover\b[^>]*>(?:(?!<\/mover>)[\s\S])*?<\/mover>/gi, (mover) => {
    if (!/<mo\b[^>]*>−<\/mo><\/mover>$/i.test(mover)) return mover;
    oversetBars += 1;
    return mover
      .replace(/^<mover\b[^>]*>/i, '<mover accent="true">')
      .replace(/<mo\b[^>]*>−<\/mo><\/mover>$/i, '<mo accent="true">¯</mo></mover>');
  });
  normalized = normalized.replace(/<mi\b[^>]*>\/<\/mi>/gi, () => {
    normalizedSlashes += 1;
    return "<mo>/</mo>";
  });
  normalized = normalized.replace(/<mo\b[^>]*>([()])<\/mo>/gi, (whole, parenthesis) => {
    normalizedParentheses += 1;
    return `<mo>${parenthesis}</mo>`;
  });
  return {
    html: normalized,
    stats: { oversetBars, collapsedAccents: 0, normalizedSlashes, normalizedParentheses }
  };
}

function parseMathElements(source, display) {
  const matches = [];
  for (const match of source.matchAll(new RegExp(MATH_ELEMENT.source, "gi"))) {
    const kind = /\bdisplay="([^"]+)"/i.exec(match[1])?.[1]?.toLowerCase();
    if (!display || kind === display) {
      matches.push({
        start: match.index,
        end: match.index + match[0].length,
        html: match[0],
        attributes: match[1],
        inner: match[2],
        display: kind
      });
    }
  }
  return matches;
}

function decodeHtmlEntities(value) {
  return String(value).replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos|#39);/gi, (entity, token) => {
    const lower = token.toLowerCase();
    if (lower === "amp") return "&";
    if (lower === "lt") return "<";
    if (lower === "gt") return ">";
    if (lower === "quot") return '"';
    if (lower === "apos" || lower === "#39") return "'";
    if (lower.startsWith("#x")) return String.fromCodePoint(Number.parseInt(lower.slice(2), 16));
    return String.fromCodePoint(Number.parseInt(lower.slice(1), 10));
  });
}

function annotationText(fragment) {
  return decodeHtmlEntities(
    Array.from(fragment.matchAll(/<annotation\b[^>]*encoding="application\/x-tex"[^>]*>([\s\S]*?)<\/annotation>/gi))
      .map((match) => match[1].trim())
      .join(" ")
  );
}

function presentationMathml(fragment) {
  return String(fragment)
    .replace(/<annotation\b[^>]*>[\s\S]*?<\/annotation>/gi, "")
    .replace(/^\s*<semantics\b[^>]*>\s*/i, "")
    .replace(/\s*<\/semantics>\s*$/i, "")
    .trim();
}

function makePart(fragment, altText) {
  const presentation = normalizeNativeMathml(presentationMathml(fragment));
  validateMathmlFragment(presentation);
  return {
    marker: `[[ONENOTE_NATIVE_MATH_${crypto.randomUUID()}]]`,
    // OneNote sometimes chooses the TeX annotation as a linear fallback and
    // spills part of the equation into ordinary text. Keep TeX in altText for
    // auditing, and send only Presentation MathML to the native importer.
    mathml: presentation,
    altText: altText || undefined
  };
}

function convertMath(html) {
  const sourceMath = parseMathElements(html);
  const sourceDisplayMath = sourceMath.filter((item) => item.display === "block").length;
  const sourceInlineMath = sourceMath.filter((item) => item.display === "inline").length;
  const sourceAnnotations = sourceMath.reduce(
    (total, item) => total + (item.inner.match(/<annotation\b[^>]*encoding="application\/x-tex"/gi)?.length || 0),
    0
  );
  const nativeMathParts = [];

  html = html.replace(MATH_ELEMENT, (whole, attributes, inner) => {
    const part = makePart(inner, annotationText(inner));
    nativeMathParts.push(part);
    return `<span style="font-family:'Cambria Math'">&#8203;${part.marker}&#8203;</span>`;
  });

  if (/<math\b/i.test(html)) {
    throw new Error("Raw MathML remained in the generated OneNote HTML.");
  }
  if (/<span\b[^>]*class="[^"]*\bmath\b/i.test(html)) {
    throw new Error("Pandoc emitted an uncompiled math span.");
  }
  const markerCount = html.match(NATIVE_MARKER)?.length || 0;
  if (markerCount !== nativeMathParts.length) {
    throw new Error(`Generated ${nativeMathParts.length} math parts but found ${markerCount} HTML markers.`);
  }
  const preservedTexAlternatives = nativeMathParts.filter((part) => part.altText).length;
  if (sourceAnnotations !== sourceMath.length || preservedTexAlternatives !== sourceMath.length) {
    throw new Error(
      `Formula fidelity check failed: source math=${sourceMath.length}, source annotations=${sourceAnnotations}, output objects=${nativeMathParts.length}, TeX alternatives=${preservedTexAlternatives}.`
    );
  }

  return {
    htmlBody: html,
    nativeMathParts,
    stats: {
      sourceMath: sourceMath.length,
      sourceInlineMath,
      sourceDisplayMath,
      nativeMathObjects: nativeMathParts.length,
      combinedInlineGroups: 0,
      preservedTexAnnotations: preservedTexAlternatives
    }
  };
}

export function stageMathForWrites(converted, maxNativeMath) {
  if (converted.nativeMathParts.length <= maxNativeMath) {
    return { ...converted, stagedMathBatches: [] };
  }

  const partByMarker = new Map(converted.nativeMathParts.map((part) => [part.marker, part]));
  const candidates = [];
  for (const match of converted.htmlBody.matchAll(new RegExp(TEXT_BLOCK.source, "gi"))) {
    const markers = match[3].match(NATIVE_MARKER) || [];
    if (markers.length) {
      candidates.push({
        index: match.index,
        whole: match[0],
        markers,
        tag: match[1]
      });
    }
  }
  candidates.sort((left, right) => right.markers.length - left.markers.length || left.index - right.index);

  const selected = [];
  let stagedCount = 0;
  const needed = converted.nativeMathParts.length - maxNativeMath;
  for (const candidate of candidates) {
    selected.push(candidate);
    stagedCount += candidate.markers.length;
    if (stagedCount >= needed) break;
  }
  if (stagedCount < needed) {
    throw new Error(
      `Unable to stage ${needed} of ${converted.nativeMathParts.length} formulas inside targetable text blocks.`
    );
  }

  const placeholderByMarker = new Map();
  for (const candidate of selected) {
    for (const marker of candidate.markers) {
      const id = marker.slice("[[ONENOTE_NATIVE_MATH_".length, -2);
      placeholderByMarker.set(marker, `[[ONENOTE_STAGED_MATH_${id}]]`);
    }
  }
  const htmlBody = converted.htmlBody.replace(NATIVE_MARKER, (marker) => placeholderByMarker.get(marker) || marker);
  const nativeMathParts = converted.nativeMathParts.filter((part) => !placeholderByMarker.has(part.marker));
  const stagedBlocks = selected
    .sort((left, right) => left.index - right.index)
    .map((candidate) => ({
      tag: candidate.tag,
      probePlaceholder: placeholderByMarker.get(candidate.markers[0]),
      replacementHtml: candidate.whole,
      nativeMathParts: candidate.markers.map((marker) => partByMarker.get(marker))
    }));
  const stagedMathBatches = [];
  for (let index = 0; index < stagedBlocks.length; index += 20) {
    const blocks = stagedBlocks.slice(index, index + 20);
    const nativeCount = blocks.reduce((total, block) => total + block.nativeMathParts.length, 0);
    if (nativeCount > maxNativeMath) {
      throw new Error(`A staged formula batch contains ${nativeCount} parts; the limit is ${maxNativeMath}.`);
    }
    stagedMathBatches.push({ blocks });
  }

  const initialMarkers = htmlBody.match(NATIVE_MARKER)?.length || 0;
  if (initialMarkers !== nativeMathParts.length) {
    throw new Error(`Initial stage has ${initialMarkers} markers but ${nativeMathParts.length} math parts.`);
  }
  return {
    ...converted,
    htmlBody,
    nativeMathParts,
    stagedMathBatches,
    stats: {
      ...converted.stats,
      initialNativeMathObjects: nativeMathParts.length,
      stagedMathObjects: stagedCount,
      stagedTextBlocks: stagedBlocks.length,
      stagedWriteBatches: stagedMathBatches.length
    }
  };
}

export function convertMarkdownToOneNote(markdown, options = {}) {
  const maxNativeMath = Number.isInteger(options.maxNativeMath)
    ? options.maxNativeMath
    : DEFAULT_MAX_NATIVE_MATH;
  if (maxNativeMath < 1 || maxNativeMath > DEFAULT_MAX_NATIVE_MATH) {
    throw new Error(`maxNativeMath must be an integer from 1 to ${DEFAULT_MAX_NATIVE_MATH}.`);
  }
  const rendered = renderMarkdown(String(markdown));
  const converted = stageMathForWrites(convertMath(rendered.html), maxNativeMath);
  return {
    title: options.title || "Untitled",
    htmlBody: converted.htmlBody,
    nativeMathParts: converted.nativeMathParts,
    stagedMathBatches: converted.stagedMathBatches,
    imageParts: [],
    stats: {
      ...converted.stats,
      markdownBytes: Buffer.byteLength(String(markdown), "utf8"),
      htmlBytes: Buffer.byteLength(converted.htmlBody, "utf8"),
      normalizedOversetBars: rendered.normalization.oversetBars,
      collapsedAccentMovers: rendered.normalization.collapsedAccents,
      normalizedSlashes: rendered.normalization.normalizedSlashes,
      normalizedParentheses: rendered.normalization.normalizedParentheses,
      pandocWarnings: rendered.warnings ? rendered.warnings.split(/\r?\n/) : []
    }
  };
}

function main() {
  const { inputPath, outputPath, maxNativeMath, title } = parseArgs(process.argv.slice(2));
  const markdown = fs.readFileSync(inputPath, "utf8");
  const payload = convertMarkdownToOneNote(markdown, {
    title: title || path.basename(inputPath, path.extname(inputPath)),
    maxNativeMath
  });
  // Keep the transport JSON ASCII-only so Windows PowerShell 5 and JSON-RPC
  // relays cannot corrupt Greek letters, math symbols, or astral characters.
  const transportJson = JSON.stringify(payload, null, 2).replace(
    /[^\x00-\x7f]/g,
    (character) => `\\u${character.charCodeAt(0).toString(16).padStart(4, "0")}`
  );
  fs.writeFileSync(outputPath, `${transportJson}\n`, "utf8");
  process.stdout.write(`${JSON.stringify(payload.stats, null, 2)}\n`);
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  try {
    main();
  } catch (error) {
    process.stderr.write(`${error.message || error}\n`);
    process.exitCode = 1;
  }
}
