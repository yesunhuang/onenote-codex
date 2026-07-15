import { readJson, writeJson } from "./storage.mjs";

export const EMPTY_POLICY = Object.freeze({
  version: 1,
  read: [],
  write: [],
  deny: [],
  updatedAt: null
});

function uniqueStrings(values) {
  return Array.from(new Set((values || []).map(String).map((value) => value.trim()).filter(Boolean)));
}

export function normalizePolicy(input) {
  return {
    version: 1,
    read: uniqueStrings(input?.read),
    write: uniqueStrings(input?.write),
    deny: uniqueStrings(input?.deny),
    updatedAt: input?.updatedAt || new Date().toISOString()
  };
}

export async function loadPolicy(store) {
  return normalizePolicy(await readJson(store.policyPath, EMPTY_POLICY));
}

export async function savePolicy(store, policy) {
  await writeJson(store.policyPath, normalizePolicy(policy));
}

export function notebookAccess(policy, notebookId) {
  const id = String(notebookId || "");
  if (!id) return "none";
  if (policy.deny.includes(id)) return "deny";
  if (policy.write.includes(id)) return "write";
  if (policy.read.includes(id)) return "read";
  return "none";
}

export function canRead(policy, notebookId) {
  const access = notebookAccess(policy, notebookId);
  return access === "read" || access === "write";
}

export function canWrite(policy, notebookId) {
  return notebookAccess(policy, notebookId) === "write";
}

export function assertReadable(policy, notebookId) {
  const access = notebookAccess(policy, notebookId);
  if (access === "deny") {
    throw new AccessDeniedError("Notebook is explicitly denied.");
  }
  if (access === "none") {
    throw new AccessDeniedError("Notebook is not in the read allowlist.");
  }
}

export function assertWritable(policy, notebookId) {
  const access = notebookAccess(policy, notebookId);
  if (access === "deny") {
    throw new AccessDeniedError("Notebook is explicitly denied.");
  }
  if (access !== "write") {
    throw new AccessDeniedError("Notebook is not in the write allowlist.");
  }
}

export function publicPolicySummary(policy) {
  return {
    version: policy.version,
    readNotebookIds: policy.read,
    writeNotebookIds: policy.write,
    denyNotebookIds: policy.deny,
    readCount: policy.read.length,
    writeCount: policy.write.length,
    denyCount: policy.deny.length,
    updatedAt: policy.updatedAt
  };
}

export class AccessDeniedError extends Error {
  constructor(message) {
    super(message);
    this.name = "AccessDeniedError";
  }
}
