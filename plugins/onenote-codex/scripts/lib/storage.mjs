import { mkdir, readFile, rename, writeFile } from "node:fs/promises";
import { existsSync } from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";

export function pluginRootFromModule(importMetaUrl) {
  return path.resolve(path.dirname(fileURLToPath(importMetaUrl)), "..");
}

export function defaultDataDir(pluginRoot) {
  if (process.env.ONENOTE_CODEX_HOME) {
    return path.resolve(process.env.ONENOTE_CODEX_HOME);
  }
  if (process.platform === "win32" && process.env.LOCALAPPDATA) {
    return path.join(process.env.LOCALAPPDATA, "CodexOneNote");
  }
  const home = os.homedir();
  if (home) {
    return path.join(home, ".codex-onenote");
  }
  return path.join(pluginRoot, ".data");
}

export async function ensureDir(dir) {
  await mkdir(dir, { recursive: true });
}

export async function readJson(filePath, fallback = null) {
  try {
    const text = await readFile(filePath, "utf8");
    return JSON.parse(text);
  } catch (error) {
    if (error && error.code === "ENOENT") {
      return fallback;
    }
    throw error;
  }
}

export async function writeJson(filePath, value) {
  await ensureDir(path.dirname(filePath));
  const tempPath = `${filePath}.${process.pid}.tmp`;
  await writeFile(tempPath, `${JSON.stringify(value, null, 2)}\n`, "utf8");
  await rename(tempPath, filePath);
}

export function hasFile(filePath) {
  return existsSync(filePath);
}

export function createStore(pluginRoot) {
  const dataDir = defaultDataDir(pluginRoot);
  return {
    dataDir,
    configPath: path.join(dataDir, "config.json"),
    tokenPath: path.join(dataDir, "token.json"),
    pendingAuthPath: path.join(dataDir, "pending-auth.json"),
    policyPath: path.join(dataDir, "policy.json"),
    pendingWritesPath: path.join(dataDir, "pending-writes.json")
  };
}
