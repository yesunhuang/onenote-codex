import assert from "node:assert/strict";
import path from "node:path";
import { mkdtemp, rm } from "node:fs/promises";
import { consumePreparedWrite, prepareWrite, summarizeOperation } from "./lib/writes.mjs";

const testRoot = process.env.ONENOTE_CODEX_TEST_TMP || process.cwd();
const dataDir = await mkdtemp(path.join(testRoot, "onenote-writes-"));
const store = { pendingWritesPath: path.join(dataDir, "pending-writes.json") };

try {
  const create = await prepareWrite(store, {
    kind: "createPage",
    writeContext: "createPage",
    confirmationRequired: false,
    notebookId: "notebook",
    sectionId: "section",
    title: "title",
    html: "<html></html>",
    imageParts: []
  });
  assert.equal(summarizeOperation(create.operation).confirmationRequired, false);
  assert.equal((await consumePreparedWrite(store, create.token)).kind, "createPage");

  const correction = await prepareWrite(store, {
    kind: "patchPage",
    writeContext: "verificationFix",
    confirmationRequired: false,
    notebookId: "notebook",
    pageId: "page",
    commands: [{ target: "p:1", action: "replace", content: "<p>fixed</p>" }],
    imageParts: []
  });
  assert.equal((await consumePreparedWrite(store, correction.token)).writeContext, "verificationFix");

  const modification = await prepareWrite(store, {
    kind: "patchPage",
    writeContext: "modifyExistingPage",
    confirmationRequired: true,
    notebookId: "notebook",
    pageId: "page",
    commands: [{ target: "p:1", action: "replace", content: "<p>changed</p>" }],
    imageParts: []
  });
  await assert.rejects(
    consumePreparedWrite(store, modification.token),
    /requires explicit user confirmation/
  );
  assert.equal((await consumePreparedWrite(store, modification.token, true)).kind, "patchPage");
} finally {
  await rm(dataDir, { recursive: true, force: true });
}

console.log("write confirmation tests passed");
