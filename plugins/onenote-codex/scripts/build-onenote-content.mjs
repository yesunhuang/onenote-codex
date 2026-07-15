#!/usr/bin/env node
import fs from "node:fs/promises";
import path from "node:path";
import { buildRichContent } from "./lib/authoring.mjs";

const MIME_BY_EXTENSION = new Map([
  [".png", "image/png"],
  [".jpg", "image/jpeg"],
  [".jpeg", "image/jpeg"],
  [".gif", "image/gif"],
  [".bmp", "image/bmp"],
  [".tif", "image/tiff"],
  [".tiff", "image/tiff"]
]);

const [inputPath, outputPath] = process.argv.slice(2);
if (!inputPath || process.argv.includes("--help")) {
  console.error("Usage: node scripts/build-onenote-content.mjs <document.json> [payload.json]");
  process.exit(inputPath ? 0 : 2);
}

const absoluteInput = path.resolve(inputPath);
const source = JSON.parse(await fs.readFile(absoluteInput, "utf8"));
const imageParts = [];
let imageNumber = 0;

for (const block of source.blocks || []) {
  if (block?.type !== "image" || !block.file) continue;
  const filePath = path.resolve(path.dirname(absoluteInput), block.file);
  const extension = path.extname(filePath).toLowerCase();
  const mimeType = block.mimeType || MIME_BY_EXTENSION.get(extension);
  if (!mimeType) throw new Error(`Cannot infer image MIME type for ${filePath}; set mimeType.`);
  const name = block.partName || `image-${++imageNumber}`;
  const bytes = await fs.readFile(filePath);
  imageParts.push({ name, mimeType, base64: bytes.toString("base64") });
  block.src = `name:${name}`;
  delete block.file;
  delete block.partName;
  delete block.mimeType;
}

const result = buildRichContent(source);
const payload = {
  ...(result.title ? { title: result.title } : {}),
  htmlBody: result.htmlBody,
  nativeMathParts: result.nativeMathParts,
  imageParts,
  stats: result.stats
};
const json = `${JSON.stringify(payload, null, 2)}\n`;
if (outputPath) {
  await fs.writeFile(path.resolve(outputPath), json, "utf8");
} else {
  process.stdout.write(json);
}
