import assert from "node:assert/strict";
import { normalizePolicy, notebookAccess, canRead, canWrite } from "./lib/policy.mjs";
import { validateImageParts, validatePatchCommands } from "./lib/html.mjs";

const policy = normalizePolicy({
  read: ["read-only", "both", "private"],
  write: ["both", "private"],
  deny: ["private"]
});

assert.equal(notebookAccess(policy, "read-only"), "read");
assert.equal(notebookAccess(policy, "both"), "write");
assert.equal(notebookAccess(policy, "private"), "deny");
assert.equal(notebookAccess(policy, "missing"), "none");
assert.equal(canRead(policy, "both"), true);
assert.equal(canWrite(policy, "read-only"), false);
assert.throws(() => validatePatchCommands([{ target: "body", action: "append", content: "<script>x</script>" }]));
assert.deepEqual(validatePatchCommands([{ target: "body", action: "append", content: "<p>ok</p>" }])[0].action, "append");
const base64 = Buffer.from("image bytes").toString("base64");
assert.equal(validateImageParts(
  [{ name: "photo-1", mimeType: "image/png", base64 }],
  ['<img src="name:photo-1" />']
).length, 1);
assert.throws(() => validateImageParts([], ['<img src="name:missing" />']));

console.log("policy tests passed");
