export function escapeHtml(value) {
  return String(value)
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

const MAX_IMAGE_PARTS = 5;
const MAX_IMAGE_BYTES = 10 * 1024 * 1024;

export function buildPageHtml(title, bodyHtml) {
  const body = String(bodyHtml || "").trim();
  rejectUnsafeHtml(body);
  return [
    "<!DOCTYPE html>",
    "<html>",
    "<head>",
    `<title>${escapeHtml(title || "Untitled")}</title>`,
    "</head>",
    "<body>",
    body || "<p></p>",
    "</body>",
    "</html>"
  ].join("");
}

export function rejectUnsafeHtml(html) {
  if (/<\s*(script|iframe)\b/i.test(String(html || ""))) {
    throw new Error("HTML containing script or iframe tags is not allowed.");
  }
}

export function validatePatchCommands(commands) {
  if (!Array.isArray(commands) || commands.length === 0) {
    throw new Error("commands must be a non-empty array.");
  }
  if (commands.length > 20) {
    throw new Error("A single prepared write can contain at most 20 patch commands.");
  }
  const allowedActions = new Set(["append", "prepend", "insert", "replace", "delete"]);
  const allowedPositions = new Set(["before", "after", undefined, null, ""]);
  return commands.map((command) => {
    if (!command || typeof command !== "object") {
      throw new Error("Each patch command must be an object.");
    }
    const action = String(command.action || "");
    if (!allowedActions.has(action)) {
      throw new Error(`Unsupported patch action: ${action}`);
    }
    const target = String(command.target || "").trim();
    if (!target) {
      throw new Error("Patch command target is required.");
    }
    const position = command.position || undefined;
    if (!allowedPositions.has(position)) {
      throw new Error(`Unsupported patch position: ${position}`);
    }
    const content = command.content === undefined ? undefined : String(command.content);
    if (content) rejectUnsafeHtml(content);
    return { target, action, position, content };
  });
}

export function validateImageParts(parts, htmlFragments = []) {
  if (parts === undefined || parts === null) return [];
  if (!Array.isArray(parts)) {
    throw new Error("imageParts must be an array.");
  }
  if (parts.length > MAX_IMAGE_PARTS) {
    throw new Error(`A write can contain at most ${MAX_IMAGE_PARTS} binary image parts.`);
  }

  const seen = new Set();
  let totalBytes = 0;
  const normalized = parts.map((part) => {
    if (!part || typeof part !== "object") {
      throw new Error("Each image part must be an object.");
    }
    const name = String(part.name || "");
    if (!/^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$/.test(name)) {
      throw new Error(`Invalid image part name: ${name || "(empty)"}`);
    }
    if (seen.has(name)) {
      throw new Error(`Duplicate image part name: ${name}`);
    }
    seen.add(name);

    const mimeType = String(part.mimeType || "").toLowerCase();
    if (!/^image\/[a-z0-9][a-z0-9.+-]*$/.test(mimeType)) {
      throw new Error(`Invalid image MIME type for ${name}: ${mimeType || "(empty)"}`);
    }

    const base64 = String(part.base64 || "").replace(/\s+/g, "");
    if (!base64 || !/^[A-Za-z0-9+/]*={0,2}$/.test(base64) || base64.length % 4 !== 0) {
      throw new Error(`Invalid base64 image data for ${name}.`);
    }
    const bytes = Buffer.from(base64, "base64");
    if (bytes.length === 0 || bytes.toString("base64") !== base64) {
      throw new Error(`Invalid or non-canonical base64 image data for ${name}.`);
    }
    totalBytes += bytes.length;
    return { name, mimeType, base64 };
  });

  if (totalBytes > MAX_IMAGE_BYTES) {
    throw new Error(`Binary images exceed the ${MAX_IMAGE_BYTES} byte per-write limit.`);
  }

  const html = htmlFragments.map(String).join("\n");
  const references = Array.from(
    html.matchAll(/(?:src|data-render-src)\s*=\s*["']name:([^"']+)["']/gi),
    (match) => match[1]
  );
  for (const name of references) {
    if (!seen.has(name)) {
      throw new Error(`HTML references missing image part: ${name}`);
    }
  }
  for (const name of seen) {
    if (!references.includes(name)) {
      throw new Error(`Image part is not referenced by HTML: ${name}`);
    }
  }
  return normalized;
}
