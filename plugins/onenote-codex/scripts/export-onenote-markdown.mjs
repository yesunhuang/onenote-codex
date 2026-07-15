import fs from "node:fs";
import path from "node:path";

import { convertOneNoteHtmlToMarkdown } from "./lib/markdown-export.mjs";

const [inputArg, outputArg] = process.argv.slice(2);
if (!inputArg || !outputArg) {
  process.stderr.write("Usage: node export-onenote-markdown.mjs <onenote.html> <output.md>\n");
  process.exitCode = 1;
} else {
  try {
    const inputPath = path.resolve(inputArg);
    const outputPath = path.resolve(outputArg);
    const converted = convertOneNoteHtmlToMarkdown(fs.readFileSync(inputPath, "utf8"));
    fs.writeFileSync(outputPath, converted.markdown, "utf8");
    process.stdout.write(`${JSON.stringify(converted.stats, null, 2)}\n`);
  } catch (error) {
    process.stderr.write(`${error.message || error}\n`);
    process.exitCode = 1;
  }
}
