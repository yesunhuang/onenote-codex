import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { fileURLToPath } from "node:url";

if (process.platform !== "win32") {
  console.log("MCP stdio UTF-8 test skipped outside Windows");
  process.exit(0);
}

const scriptsDir = path.dirname(fileURLToPath(import.meta.url));
const pluginRoot = path.resolve(scriptsDir, "..");
const runner = path.join(scriptsDir, "run-onenote-mcp.ps1");
const manifest = JSON.parse(await readFile(path.join(pluginRoot, ".codex-plugin", "plugin.json"), "utf8"));

const requests = [
  { jsonrpc: "2.0", id: 1, method: "initialize", params: {} },
  {
    jsonrpc: "2.0",
    id: 2,
    method: "tools/call",
    params: { name: "onenote_runtime_status", arguments: {} }
  },
  {
    jsonrpc: "2.0",
    id: 3,
    method: "tools/call",
    params: {
      name: "onenote_build_rich_content",
      arguments: {
        document: {
          title: "中文标题｜UTF-8",
          blocks: [{ type: "paragraph", text: "中文正文、γ 与 θ 必须原样往返。" }]
        }
      }
    }
  }
];

const child = spawn("powershell.exe", [
  "-NoProfile",
  "-ExecutionPolicy",
  "Bypass",
  "-File",
  runner
], {
  env: { ...process.env, ONENOTE_CODEX_NODE: process.execPath },
  stdio: ["pipe", "pipe", "pipe"]
});

let stdout = "";
let stderr = "";
child.stdout.setEncoding("utf8");
child.stderr.setEncoding("utf8");
child.stdout.on("data", (chunk) => { stdout += chunk; });
child.stderr.on("data", (chunk) => { stderr += chunk; });
child.stdin.end(`${requests.map((request) => JSON.stringify(request)).join("\n")}\n`, "utf8");

const exitCode = await new Promise((resolve, reject) => {
  child.once("error", reject);
  child.once("close", resolve);
});
assert.equal(exitCode, 0, stderr || stdout);

const responses = stdout.trim().split(/\r?\n/).filter(Boolean).map((line) => JSON.parse(line));
const byId = new Map(responses.map((response) => [response.id, response]));
assert.equal(byId.get(1)?.result?.serverInfo?.version, manifest.version);
assert.equal(byId.get(2)?.result?.structuredContent?.version, manifest.version);
assert.match(byId.get(2)?.result?.structuredContent?.skillPath || "", /skills[\\/]onenote[\\/]SKILL\.md$/);
assert.equal(byId.get(3)?.result?.structuredContent?.title, "中文标题｜UTF-8");
assert.match(byId.get(3)?.result?.structuredContent?.htmlBody || "", /中文正文、γ 与 θ 必须原样往返/);

console.log("MCP stdio UTF-8 and runtime version tests passed");
