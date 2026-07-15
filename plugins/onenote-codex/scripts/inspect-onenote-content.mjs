#!/usr/bin/env node
import fs from "node:fs/promises";
import { inspectSavedHtml } from "./lib/authoring.mjs";

const [inputPath] = process.argv.slice(2);
if (!inputPath || process.argv.includes("--help")) {
  console.error("Usage: node scripts/inspect-onenote-content.mjs <readback.html>");
  process.exit(inputPath ? 0 : 2);
}

const html = await fs.readFile(inputPath, "utf8");
const result = inspectSavedHtml(html);
process.stdout.write(`${JSON.stringify(result, null, 2)}\n`);
if (result.mathErrors.length) process.exitCode = 1;
