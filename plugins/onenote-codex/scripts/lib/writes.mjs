import crypto from "node:crypto";
import { readJson, writeJson } from "./storage.mjs";

const TEN_MINUTES = 10 * 60 * 1000;

export async function prepareWrite(store, operation) {
  const pending = await loadPendingWrites(store);
  const token = crypto.randomBytes(18).toString("base64url");
  pending[token] = {
    token,
    operation,
    createdAt: new Date().toISOString(),
    expiresAt: new Date(Date.now() + TEN_MINUTES).toISOString()
  };
  await writeJson(store.pendingWritesPath, pending);
  return pending[token];
}

export async function consumePreparedWrite(store, token, userConfirmed = false) {
  const pending = await loadPendingWrites(store);
  const item = pending[token];
  if (!item) {
    throw new Error("Prepared write token was not found.");
  }
  if (Date.parse(item.expiresAt) < Date.now()) {
    delete pending[token];
    await writeJson(store.pendingWritesPath, pending);
    throw new Error("Prepared write token has expired.");
  }
  if (item.operation.confirmationRequired && userConfirmed !== true) {
    throw new Error("This write modifies an existing page and requires explicit user confirmation.");
  }
  delete pending[token];
  await writeJson(store.pendingWritesPath, pending);
  return item.operation;
}

export async function clearPreparedWrites(store) {
  await writeJson(store.pendingWritesPath, {});
}

async function loadPendingWrites(store) {
  const pending = await readJson(store.pendingWritesPath, {});
  for (const [token, item] of Object.entries(pending)) {
    if (!item?.expiresAt || Date.parse(item.expiresAt) < Date.now()) {
      delete pending[token];
    }
  }
  return pending;
}

export function summarizeOperation(operation) {
  if (operation.kind === "createPage") {
    return {
      kind: "createPage",
      writeContext: operation.writeContext,
      confirmationRequired: operation.confirmationRequired,
      notebookId: operation.notebookId,
      sectionId: operation.sectionId,
      parentPageId: operation.parentPageId || null,
      title: operation.title,
      htmlBytes: Buffer.byteLength(operation.html || "", "utf8"),
      nativeMath: operation.nativeMathParts?.length || 0,
      images: summarizeImages(operation.imageParts)
    };
  }
  if (operation.kind === "createMarkdownPage") {
    const stagedBlocks = (operation.stagedMathBatches || []).flatMap((batch) => batch.blocks || []);
    const stagedMath = stagedBlocks.reduce((total, block) => total + (block.nativeMathParts?.length || 0), 0);
    return {
      kind: "createMarkdownPage",
      writeContext: operation.writeContext,
      confirmationRequired: operation.confirmationRequired,
      notebookId: operation.notebookId,
      sectionId: operation.sectionId,
      parentPageId: operation.parentPageId || null,
      title: operation.title,
      markdownBytes: operation.conversionStats?.markdownBytes || 0,
      htmlBytes: Buffer.byteLength(operation.html || "", "utf8"),
      nativeMath: (operation.nativeMathParts?.length || 0) + stagedMath,
      initialNativeMath: operation.nativeMathParts?.length || 0,
      stagedMath,
      stagedWriteBatches: operation.stagedMathBatches?.length || 0
    };
  }
  if (operation.kind === "resumeMarkdownPage") {
    const stagedBlocks = (operation.stagedMathBatches || []).flatMap((batch) => batch.blocks || []);
    const stagedMath = stagedBlocks.reduce((total, block) => total + (block.nativeMathParts?.length || 0), 0);
    return {
      kind: "resumeMarkdownPage",
      writeContext: operation.writeContext,
      confirmationRequired: operation.confirmationRequired,
      notebookId: operation.notebookId,
      pageId: operation.pageId,
      parentPageId: operation.parentPageId || null,
      nativeMath: (operation.nativeMathParts?.length || 0) + stagedMath,
      stagedMath,
      stagedWriteBatches: operation.stagedMathBatches?.length || 0,
      markdownBytes: operation.conversionStats?.markdownBytes || 0
    };
  }
  if (operation.kind === "patchPage") {
    return {
      kind: "patchPage",
      writeContext: operation.writeContext,
      confirmationRequired: operation.confirmationRequired,
      notebookId: operation.notebookId,
      pageId: operation.pageId,
      commandCount: operation.commands.length,
      nativeMath: operation.nativeMathParts?.length || 0,
      images: summarizeImages(operation.imageParts),
      actions: operation.commands.map((command) => ({
        action: command.action,
        target: command.target,
        position: command.position || null,
        contentBytes: Buffer.byteLength(command.content || "", "utf8")
      }))
    };
  }
  if (operation.kind === "compactMathLayout") {
    return {
      kind: "compactMathLayout",
      writeContext: operation.writeContext,
      confirmationRequired: operation.confirmationRequired,
      notebookId: operation.notebookId,
      pageId: operation.pageId,
      compactFormulaOnlyMathTextNodes: operation.limit,
      observedLayout: operation.observedLayout
    };
  }
  return { kind: operation.kind || "unknown" };
}

function summarizeImages(parts = []) {
  return parts.map((part) => ({
    name: part.name,
    mimeType: part.mimeType,
    bytes: Buffer.from(part.base64, "base64").length
  }));
}
