import { readFileSync } from "node:fs";
import path from "node:path";
import { beginDeviceCode, completeDeviceCode } from "./lib/auth.mjs";
import {
  buildRichContent,
  inspectSavedHtml,
  validateNativeMathParts
} from "./lib/authoring.mjs";
import { buildPageHtml, validateImageParts, validatePatchCommands } from "./lib/html.mjs";
import { assertReadable, assertWritable, canRead, loadPolicy, publicPolicySummary } from "./lib/policy.mjs";
import {
  createPage,
  getNotebook,
  getPageContent,
  listPagesInSection,
  listSections,
  patchPage,
  resolvePageInNotebook
} from "./lib/graph.mjs";
import { createStore, pluginRootFromModule } from "./lib/storage.mjs";
import { consumePreparedWrite, prepareWrite, summarizeOperation } from "./lib/writes.mjs";
import {
  applyNativeMath,
  compactNativeMathLayout,
  inspectNativeMathLayout,
  probeNativeMath,
  readNativeOneNotePageXml
} from "./lib/native-onenote.mjs";
import { convertMarkdownToOneNote } from "./build-onenote-markdown.mjs";
import {
  convertNativeOneNoteXmlToMarkdown,
  convertOneNoteHtmlToMarkdown
} from "./lib/markdown-export.mjs";

const pluginRoot = pluginRootFromModule(import.meta.url);
const store = createStore(pluginRoot);
const pluginManifest = JSON.parse(readFileSync(path.join(pluginRoot, ".codex-plugin", "plugin.json"), "utf8"));
const runtimeVersion = String(pluginManifest.version || "0.0.0");
const oneNoteSkillPath = path.join(pluginRoot, "skills", "onenote", "SKILL.md");

const tools = [
  {
    name: "onenote_runtime_status",
    title: "Show OneNote plugin runtime status",
    description: "Return the installed plugin version and the OneNote skill path without reading notebook data.",
    inputSchema: objectSchema({})
  },
  {
    name: "onenote_auth_begin",
    title: "Start OneNote sign-in",
    description: "Start Microsoft device-code sign-in. This does not read or list notebooks.",
    inputSchema: objectSchema({})
  },
  {
    name: "onenote_auth_complete",
    title: "Complete OneNote sign-in",
    description: "Poll for completion of a previously started Microsoft device-code sign-in.",
    inputSchema: objectSchema({
      timeoutSeconds: { type: "number", minimum: 1, maximum: 300, default: 60 }
    })
  },
  {
    name: "onenote_policy_status",
    title: "Show OneNote access policy",
    description: "Return notebook ID allowlist and denylist status without exposing unapproved notebook names.",
    inputSchema: objectSchema({})
  },
  {
    name: "onenote_list_notebooks",
    title: "List approved OneNote notebooks",
    description: "List only notebooks explicitly approved for read or write access. Denied and unconfigured notebooks are never returned.",
    inputSchema: objectSchema({})
  },
  {
    name: "onenote_list_sections",
    title: "List sections in an approved notebook",
    description: "List sections for a notebook that is in the read or write allowlist.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 }
    }, ["notebookId"])
  },
  {
    name: "onenote_list_pages",
    title: "List pages in an approved notebook",
    description: "List pages for an approved notebook, optionally limited to one section.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      sectionId: { type: "string" },
      limit: { type: "number", minimum: 1, maximum: 100, default: 50 }
    }, ["notebookId"])
  },
  {
    name: "onenote_build_rich_content",
    title: "Build OneNote rich content",
    description: "Build escaped OneNote HTML plus nativeMathParts for editable equations, bordered tables, public images, lists, and hyperlinks. Pass both htmlBody and nativeMathParts to a prepare tool.",
    inputSchema: objectSchema({
      document: {
        type: "object",
        properties: {
          title: { type: "string" },
          blocks: {
            type: "array",
            minItems: 1,
            items: { type: "object", additionalProperties: true }
          }
        },
        required: ["blocks"],
        additionalProperties: false
      }
    }, ["document"])
  },
  {
    name: "onenote_convert_markdown",
    title: "Convert Markdown to OneNote content",
    description: "Convert Markdown to OneNote HTML and native editable equations. Formula-heavy pages are split into safe staged batches automatically.",
    inputSchema: objectSchema({
      markdown: { type: "string", minLength: 1 },
      title: { type: "string", minLength: 1 },
      maxNativeMath: { type: "number", minimum: 1, maximum: 200, default: 200 }
    }, ["markdown"])
  },
  {
    name: "onenote_export_page_markdown",
    title: "Export an approved OneNote page to Markdown",
    description: "Read a complete approved page and convert its prose, lists, formatting, and MathML equations to Markdown with TeX math environments.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      pageId: { type: "string", minLength: 1 },
      maxBytes: { type: "number", minimum: 1000, maximum: 1000000, default: 1000000 }
    }, ["notebookId", "pageId"])
  },
  {
    name: "onenote_get_page_content",
    title: "Read approved OneNote page content",
    description: "Read HTML content for a page after verifying the page belongs to the approved notebook.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      pageId: { type: "string", minLength: 1 },
      includeIds: { type: "boolean", default: true },
      maxBytes: { type: "number", minimum: 1000, maximum: 1000000, default: 200000 }
    }, ["notebookId", "pageId"])
  },
  {
    name: "onenote_inspect_page_content",
    title: "Inspect approved OneNote page structure",
    description: "Read a complete approved page and report MathML, table, image, and hyperlink counts plus MathML arity errors.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      pageId: { type: "string", minLength: 1 },
      maxBytes: { type: "number", minimum: 1000, maximum: 1000000, default: 1000000 }
    }, ["notebookId", "pageId"])
  },
  {
    name: "onenote_inspect_local_math_layout",
    title: "Inspect local OneNote equation layout",
    description: "Inspect standalone native-equation text nodes on an approved page without changing it.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      pageId: { type: "string", minLength: 1 }
    }, ["notebookId", "pageId"])
  },
  {
    name: "onenote_prepare_create_page",
    title: "Prepare OneNote page creation",
    description: "Prepare a new page write in an approved write notebook. New pages do not require user confirmation; apply the returned token immediately, then verify by readback.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      sectionId: { type: "string", minLength: 1 },
      parentPageId: { type: "string", minLength: 1 },
      title: { type: "string", minLength: 1 },
      htmlBody: { type: "string", minLength: 1 },
      nativeMathParts: nativeMathPartsSchema(),
      imageParts: imagePartsSchema()
    }, ["notebookId", "sectionId", "title", "htmlBody"])
  },
  {
    name: "onenote_prepare_create_page_from_markdown",
    title: "Prepare a OneNote page from Markdown",
    description: "Convert Markdown and prepare a new OneNote page with native editable equations. Apply handles formula staging, subpage placement, spacing repair, and final readback verification.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      sectionId: { type: "string", minLength: 1 },
      parentPageId: { type: "string", minLength: 1 },
      title: { type: "string", minLength: 1 },
      markdown: { type: "string", minLength: 1 }
    }, ["notebookId", "sectionId", "title", "markdown"])
  },
  {
    name: "onenote_prepare_resume_markdown_page",
    title: "Resume an interrupted Markdown page conversion",
    description: "Prepare recovery of an existing Markdown-created page whose native equation markers remain after an interrupted apply. Existing-page confirmation rules still apply.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      pageId: { type: "string", minLength: 1 },
      parentPageId: { type: "string", minLength: 1 },
      markdown: { type: "string", minLength: 1 },
      writeContext: {
        type: "string",
        enum: ["modifyExistingPage", "verificationFix"],
        default: "modifyExistingPage"
      }
    }, ["notebookId", "pageId", "markdown"])
  },
  {
    name: "onenote_prepare_patch_page",
    title: "Prepare OneNote page patch",
    description: "Prepare a page patch. Existing-page modifications require confirmation; verification fixes for defects found during the current task's mandatory readback do not.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      pageId: { type: "string", minLength: 1 },
      writeContext: {
        type: "string",
        enum: ["modifyExistingPage", "verificationFix"],
        default: "modifyExistingPage"
      },
      commands: {
        type: "array",
        minItems: 1,
        maxItems: 20,
        items: {
          type: "object",
          properties: {
            target: { type: "string" },
            action: { type: "string", enum: ["append", "prepend", "insert", "replace", "delete"] },
            position: { type: "string", enum: ["before", "after"] },
            content: { type: "string" }
          },
          required: ["target", "action"],
          additionalProperties: false
        }
      },
      nativeMathParts: nativeMathPartsSchema(),
      imageParts: imagePartsSchema()
    }, ["notebookId", "pageId", "commands"])
  },
  {
    name: "onenote_prepare_compact_math_layout",
    title: "Prepare compact native-equation layout",
    description: "Prepare an existing-page repair that anchors standalone native equations to a normal-height text line.",
    inputSchema: objectSchema({
      notebookId: { type: "string", minLength: 1 },
      pageId: { type: "string", minLength: 1 },
      writeContext: {
        type: "string",
        enum: ["modifyExistingPage", "verificationFix"],
        default: "modifyExistingPage"
      },
      limit: { type: "number", minimum: 1, maximum: 5000, default: 5000 }
    }, ["notebookId", "pageId"])
  },
  {
    name: "onenote_apply_prepared_write",
    title: "Apply prepared OneNote write",
    description: "Apply a prepared write token. Pass userConfirmed=true only after explicit confirmation for an existing-page modification.",
    inputSchema: objectSchema({
      token: { type: "string", minLength: 1 },
      userConfirmed: { type: "boolean", default: false }
    }, ["token"])
  }
];

async function callTool(name, args) {
  switch (name) {
    case "onenote_runtime_status":
      return { name: pluginManifest.name, version: runtimeVersion, skillPath: oneNoteSkillPath };
    case "onenote_auth_begin":
      return beginDeviceCode(store);
    case "onenote_auth_complete":
      return completeDeviceCode(store, args.timeoutSeconds || 60);
    case "onenote_policy_status":
      return publicPolicySummary(await loadPolicy(store));
    case "onenote_list_notebooks":
      return listApprovedNotebooks();
    case "onenote_list_sections":
      return listApprovedSections(args.notebookId);
    case "onenote_list_pages":
      return listApprovedPages(args.notebookId, args.sectionId, args.limit || 50);
    case "onenote_build_rich_content":
      return buildRichContent(args.document);
    case "onenote_convert_markdown":
      return convertMarkdownToOneNote(args.markdown, {
        title: args.title || "Untitled",
        maxNativeMath: args.maxNativeMath || 200
      });
    case "onenote_export_page_markdown":
      return exportApprovedPageMarkdown(args);
    case "onenote_get_page_content":
      return readApprovedPage(args.notebookId, args.pageId, args.includeIds !== false, args.maxBytes || 200000);
    case "onenote_inspect_page_content":
      return inspectApprovedPage(args.notebookId, args.pageId, args.maxBytes || 1000000);
    case "onenote_inspect_local_math_layout":
      return inspectApprovedLocalMathLayout(args.notebookId, args.pageId);
    case "onenote_prepare_create_page":
      return prepareCreatePage(args);
    case "onenote_prepare_create_page_from_markdown":
      return prepareCreateMarkdownPage(args);
    case "onenote_prepare_resume_markdown_page":
      return prepareResumeMarkdownPage(args);
    case "onenote_prepare_patch_page":
      return preparePatchPage(args);
    case "onenote_prepare_compact_math_layout":
      return prepareCompactMathLayout(args);
    case "onenote_apply_prepared_write":
      return applyPreparedWrite(args.token, args.userConfirmed === true);
    default:
      throw new Error(`Unknown tool: ${name}`);
  }
}

async function listApprovedNotebooks() {
  const policy = await loadPolicy(store);
  const ids = Array.from(new Set([...policy.read, ...policy.write])).filter((id) => canRead(policy, id));
  const notebooks = [];
  for (const id of ids) {
    try {
      const notebook = await getNotebook(store, id);
      notebooks.push({
        id: notebook.id,
        displayName: notebook.displayName,
        self: notebook.self,
        lastModifiedDateTime: notebook.lastModifiedDateTime,
        access: policy.write.includes(id) ? "write" : "read"
      });
    } catch (error) {
      notebooks.push({ id, access: policy.write.includes(id) ? "write" : "read", error: error.message });
    }
  }
  return { notebooks };
}

async function listApprovedSections(notebookId) {
  const policy = await loadPolicy(store);
  assertReadable(policy, notebookId);
  const sections = await listSections(store, notebookId);
  return {
    notebookId,
    sections: sections.map((section) => ({
      id: section.id,
      displayName: section.displayName,
      self: section.self,
      lastModifiedDateTime: section.lastModifiedDateTime
    }))
  };
}

async function listApprovedPages(notebookId, sectionId, limit) {
  const policy = await loadPolicy(store);
  assertReadable(policy, notebookId);
  const sections = sectionId
    ? (await listSections(store, notebookId)).filter((section) => section.id === sectionId)
    : await listSections(store, notebookId);
  if (sectionId && sections.length === 0) {
    throw new Error("Section was not found inside the approved notebook.");
  }
  const pages = [];
  for (const section of sections) {
    if (pages.length >= limit) break;
    const sectionPages = await listPagesInSection(store, section.id, limit - pages.length);
    for (const page of sectionPages) {
      pages.push({
        id: page.id,
        title: page.title,
        sectionId: section.id,
        sectionName: section.displayName,
        contentUrl: page.contentUrl,
        lastModifiedDateTime: page.lastModifiedDateTime,
        level: page.level,
        order: page.order,
        links: page.links
      });
    }
  }
  return { notebookId, pages };
}

async function readApprovedPage(notebookId, pageId, includeIds, maxBytes) {
  const policy = await loadPolicy(store);
  assertReadable(policy, notebookId);
  const resolved = await resolvePageInNotebook(store, notebookId, pageId);
  let html = await getPageContent(store, pageId, includeIds);
  const bytes = Buffer.byteLength(html, "utf8");
  let truncated = false;
  if (bytes > maxBytes) {
    html = html.slice(0, maxBytes);
    truncated = true;
  }
  return {
    notebookId,
    sectionId: resolved.section.id,
    pageId,
    title: resolved.page.title,
    includeIds,
    bytes,
    truncated,
    html
  };
}

async function inspectApprovedPage(notebookId, pageId, maxBytes) {
  const page = await readApprovedPage(notebookId, pageId, true, maxBytes);
  return {
    notebookId: page.notebookId,
    sectionId: page.sectionId,
    pageId: page.pageId,
    title: page.title,
    bytes: page.bytes,
    truncated: page.truncated,
    stats: inspectSavedHtml(page.html)
  };
}

async function exportApprovedPageMarkdown(args) {
  const page = await readApprovedPage(args.notebookId, args.pageId, true, args.maxBytes || 1000000);
  if (page.truncated) {
    throw new Error("The approved page exceeded maxBytes; export requires a complete page read.");
  }
  const graphConverted = convertOneNoteHtmlToMarkdown(page.html, { title: page.title });
  let converted = graphConverted;
  if (graphConverted.stats.repairedListOrphans) {
    const resolved = await resolvePageInNotebook(store, args.notebookId, args.pageId);
    const oneNoteClientUrl = resolved.page.links?.oneNoteClientUrl?.href;
    if (!oneNoteClientUrl) {
      throw new Error("This legacy page needs local OneNote ordering, but it does not expose a desktop client URL.");
    }
    const local = await readNativeOneNotePageXml(oneNoteClientUrl, resolved.page.title);
    converted = convertNativeOneNoteXmlToMarkdown(local.pageXml, { title: page.title });
    converted.stats = {
      ...converted.stats,
      graphSourceMath: graphConverted.stats.sourceMath,
      graphMarkdownMath: graphConverted.stats.markdownMath,
      graphRepairedListOrphans: graphConverted.stats.repairedListOrphans,
      localXmlBytes: Buffer.byteLength(local.pageXml, "utf8")
    };
  }
  return {
    notebookId: page.notebookId,
    sectionId: page.sectionId,
    pageId: page.pageId,
    title: page.title,
    markdown: converted.markdown,
    stats: converted.stats
  };
}

async function inspectApprovedLocalMathLayout(notebookId, pageId) {
  const policy = await loadPolicy(store);
  assertReadable(policy, notebookId);
  const resolved = await resolvePageInNotebook(store, notebookId, pageId);
  const oneNoteClientUrl = resolved.page.links?.oneNoteClientUrl?.href;
  if (!oneNoteClientUrl) throw new Error("The approved page does not expose a OneNote desktop client URL.");
  return {
    notebookId,
    pageId,
    title: resolved.page.title,
    ...(await inspectNativeMathLayout(oneNoteClientUrl, resolved.page.title))
  };
}

async function prepareCompactMathLayout(args) {
  const policy = await loadPolicy(store);
  assertWritable(policy, args.notebookId);
  const resolved = await resolvePageInNotebook(store, args.notebookId, args.pageId);
  const oneNoteClientUrl = resolved.page.links?.oneNoteClientUrl?.href;
  if (!oneNoteClientUrl) throw new Error("The approved page does not expose a OneNote desktop client URL.");
  const inspection = await inspectNativeMathLayout(oneNoteClientUrl, resolved.page.title);
  const compactable = inspection.layout?.compactableFormulaOnlyMathTextNodes || 0;
  const formulaOnly = inspection.layout?.formulaOnlyMathTextNodes || 0;
  const limit = Math.min(Math.max(1, Math.trunc(args.limit || 5000)), 5000);
  if (compactable && limit < formulaOnly) {
    throw new Error(`Atomic equation compaction requires a limit of at least ${formulaOnly}; received ${limit}.`);
  }
  const planned = compactable ? formulaOnly : 0;
  if (!planned) throw new Error("No standalone native-equation text nodes need compacting.");
  const writeContext = args.writeContext || "modifyExistingPage";
  const confirmationRequired = writeContext !== "verificationFix";
  const item = await prepareWrite(store, {
    kind: "compactMathLayout",
    writeContext,
    confirmationRequired,
    notebookId: args.notebookId,
    pageId: args.pageId,
    limit: planned,
    observedLayout: inspection.layout
  });
  return {
    confirmationRequired,
    token: item.token,
    expiresAt: item.expiresAt,
    summary: summarizeOperation(item.operation)
  };
}

async function prepareCreatePage(args) {
  const policy = await loadPolicy(store);
  assertWritable(policy, args.notebookId);
  const sections = await listSections(store, args.notebookId);
  if (!sections.some((section) => section.id === args.sectionId)) {
    throw new Error("Section was not found inside the approved write notebook.");
  }
  let parentPage;
  if (args.parentPageId) {
    const resolvedParent = await resolvePageInNotebook(store, args.notebookId, args.parentPageId);
    if (resolvedParent.section.id !== args.sectionId) {
      throw new Error("The parent page must be in the target section.");
    }
    parentPage = resolvedParent.page;
  }
  const html = buildPageHtml(args.title, args.htmlBody);
  const imageParts = validateImageParts(args.imageParts, [html]);
  const nativeMathParts = validateNativeMathParts(args.nativeMathParts, [html]);
  if (nativeMathParts.length) await probeNativeMath();
  const item = await prepareWrite(store, {
    kind: "createPage",
    writeContext: "createPage",
    confirmationRequired: false,
    notebookId: args.notebookId,
    sectionId: args.sectionId,
    parentPageId: parentPage?.id,
    parentOneNoteClientUrl: parentPage?.links?.oneNoteClientUrl?.href,
    title: args.title,
    html,
    nativeMathParts,
    imageParts
  });
  return {
    confirmationRequired: false,
    token: item.token,
    expiresAt: item.expiresAt,
    summary: summarizeOperation(item.operation)
  };
}

async function prepareCreateMarkdownPage(args) {
  const policy = await loadPolicy(store);
  assertWritable(policy, args.notebookId);
  const sections = await listSections(store, args.notebookId);
  if (!sections.some((section) => section.id === args.sectionId)) {
    throw new Error("Section was not found inside the approved write notebook.");
  }
  let parentPage;
  if (args.parentPageId) {
    const resolvedParent = await resolvePageInNotebook(store, args.notebookId, args.parentPageId);
    if (resolvedParent.section.id !== args.sectionId) {
      throw new Error("The parent page must be in the target section.");
    }
    parentPage = resolvedParent.page;
  }
  const converted = convertMarkdownToOneNote(args.markdown, { title: args.title, maxNativeMath: 200 });
  const html = buildPageHtml(args.title, converted.htmlBody);
  const nativeMathParts = validateNativeMathParts(converted.nativeMathParts, [html]);
  const stagedMathBatches = converted.stagedMathBatches.map((batch) => ({
    blocks: batch.blocks.map((block) => ({
      ...block,
      nativeMathParts: validateNativeMathParts(block.nativeMathParts, [block.replacementHtml])
    }))
  }));
  const totalNativeMath = nativeMathParts.length + stagedMathBatches.reduce(
    (total, batch) => total + batch.blocks.reduce((subtotal, block) => subtotal + block.nativeMathParts.length, 0),
    0
  );
  if (totalNativeMath) await probeNativeMath();
  const item = await prepareWrite(store, {
    kind: "createMarkdownPage",
    writeContext: "createPage",
    confirmationRequired: false,
    notebookId: args.notebookId,
    sectionId: args.sectionId,
    parentPageId: parentPage?.id,
    parentOneNoteClientUrl: parentPage?.links?.oneNoteClientUrl?.href,
    title: args.title,
    html,
    nativeMathParts,
    stagedMathBatches,
    conversionStats: converted.stats
  });
  return {
    confirmationRequired: false,
    token: item.token,
    expiresAt: item.expiresAt,
    summary: summarizeOperation(item.operation)
  };
}

async function prepareResumeMarkdownPage(args) {
  const policy = await loadPolicy(store);
  assertWritable(policy, args.notebookId);
  const resolved = await resolvePageInNotebook(store, args.notebookId, args.pageId);
  let parentPage;
  if (args.parentPageId) {
    const resolvedParent = await resolvePageInNotebook(store, args.notebookId, args.parentPageId);
    if (resolvedParent.section.id !== resolved.section.id) {
      throw new Error("The parent page must be in the same section as the interrupted page.");
    }
    parentPage = resolvedParent.page;
  }
  const html = await getPageContent(store, args.pageId, true);
  const nativeMarkers = html.match(/\[\[ONENOTE_NATIVE_MATH_[0-9a-f-]{36}\]\]/gi) || [];
  const stagedMarkers = html.match(/\[\[ONENOTE_STAGED_MATH_[0-9a-f-]{36}\]\]/gi) || [];
  if (!nativeMarkers.length && !stagedMarkers.length) {
    throw new Error("The page has no native or staged equation markers to resume.");
  }
  if (nativeMarkers.length && stagedMarkers.length) {
    throw new Error("Interrupted-page recovery cannot safely mix native and staged markers in one pass.");
  }
  const converted = convertMarkdownToOneNote(args.markdown, { title: resolved.page.title, maxNativeMath: 200 });
  let nativeMathParts = [];
  let stagedMathBatches = [];
  let recoveryMathCount = 0;
  if (nativeMarkers.length) {
    if (converted.stagedMathBatches.length || converted.nativeMathParts.length !== nativeMarkers.length) {
      throw new Error(
        `Interrupted-page native recovery requires one marker stage: page markers=${nativeMarkers.length}, Markdown formulas=${converted.stats.sourceMath}.`
      );
    }
    nativeMathParts = validateNativeMathParts(
      converted.nativeMathParts.map((part, index) => ({ ...part, marker: nativeMarkers[index] })),
      [html],
      { allowExistingMath: true }
    );
    recoveryMathCount = nativeMathParts.length;
  } else {
    const stagedParts = converted.stagedMathBatches
      .flatMap((batch) => batch.blocks)
      .flatMap((block) => block.nativeMathParts);
    if (!converted.stagedMathBatches.length || stagedParts.length !== stagedMarkers.length) {
      throw new Error(
        `Interrupted-page staged recovery mismatch: page markers=${stagedMarkers.length}, staged Markdown formulas=${stagedParts.length}.`
      );
    }
    let markerOffset = 0;
    stagedMathBatches = converted.stagedMathBatches.map((batch) => ({
      blocks: batch.blocks.map((block) => {
        const probePlaceholder = stagedMarkers[markerOffset];
        markerOffset += block.nativeMathParts.length;
        return {
          ...block,
          probePlaceholder,
          nativeMathParts: validateNativeMathParts(block.nativeMathParts, [block.replacementHtml])
        };
      })
    }));
    recoveryMathCount = stagedMathBatches
      .flatMap((batch) => batch.blocks)
      .reduce((total, block) => total + block.nativeMathParts.length, 0);
  }
  const oneNoteClientUrl = resolved.page.links?.oneNoteClientUrl?.href;
  if (!oneNoteClientUrl) throw new Error("The interrupted page does not expose a OneNote desktop client URL.");
  const localPage = await readNativeOneNotePageXml(oneNoteClientUrl, resolved.page.title);
  const localExport = await convertNativeOneNoteXmlToMarkdown(localPage.pageXml, { title: resolved.page.title });
  const expectedPageMath = localExport.stats.sourceMath + recoveryMathCount;
  await probeNativeMath();
  const writeContext = args.writeContext === "verificationFix" ? "verificationFix" : "modifyExistingPage";
  const confirmationRequired = writeContext === "modifyExistingPage";
  const item = await prepareWrite(store, {
    kind: "resumeMarkdownPage",
    writeContext,
    confirmationRequired,
    notebookId: args.notebookId,
    pageId: args.pageId,
    parentPageId: parentPage?.id,
    parentOneNoteClientUrl: parentPage?.links?.oneNoteClientUrl?.href,
    nativeMathParts,
    stagedMathBatches,
    expectedPageMath,
    conversionStats: converted.stats
  });
  return {
    confirmationRequired,
    token: item.token,
    expiresAt: item.expiresAt,
    summary: summarizeOperation(item.operation)
  };
}

async function preparePatchPage(args) {
  const policy = await loadPolicy(store);
  assertWritable(policy, args.notebookId);
  await resolvePageInNotebook(store, args.notebookId, args.pageId);
  const commands = validatePatchCommands(args.commands);
  const imageParts = validateImageParts(args.imageParts, commands.map((command) => command.content || ""));
  const nativeMathParts = validateNativeMathParts(
    args.nativeMathParts,
    commands.map((command) => command.content || "")
  );
  if (nativeMathParts.length) await probeNativeMath();
  const writeContext = args.writeContext === "verificationFix" ? "verificationFix" : "modifyExistingPage";
  const confirmationRequired = writeContext === "modifyExistingPage";
  const item = await prepareWrite(store, {
    kind: "patchPage",
    writeContext,
    confirmationRequired,
    notebookId: args.notebookId,
    pageId: args.pageId,
    commands,
    nativeMathParts,
    imageParts
  });
  return {
    confirmationRequired,
    token: item.token,
    expiresAt: item.expiresAt,
    summary: summarizeOperation(item.operation)
  };
}

async function applyPreparedWrite(token, userConfirmed = false) {
  const operation = await consumePreparedWrite(store, token, userConfirmed);
  const policy = await loadPolicy(store);
  if (operation.kind === "createPage") {
    assertWritable(policy, operation.notebookId);
    const sections = await listSections(store, operation.notebookId);
    if (!sections.some((section) => section.id === operation.sectionId)) {
      throw new Error("Prepared section is no longer inside the approved write notebook.");
    }
    const page = await createPage(store, operation.sectionId, operation.html, operation.imageParts);
    const nativeMath = await applyNativeMath(
      page.links?.oneNoteClientUrl?.href,
      operation.nativeMathParts,
      { parentOneNoteClientUrl: operation.parentOneNoteClientUrl, pageTitle: page.title }
    );
    return { applied: true, operation: "createPage", page, nativeMath };
  }
  if (operation.kind === "createMarkdownPage") {
    assertWritable(policy, operation.notebookId);
    const sections = await listSections(store, operation.notebookId);
    if (!sections.some((section) => section.id === operation.sectionId)) {
      throw new Error("Prepared section is no longer inside the approved write notebook.");
    }
    const page = await createPage(store, operation.sectionId, operation.html, []);
    const oneNoteClientUrl = page.links?.oneNoteClientUrl?.href;
    const nativeMathStages = [];
    nativeMathStages.push(await applyNativeMath(oneNoteClientUrl, operation.nativeMathParts, {
      parentOneNoteClientUrl: operation.parentOneNoteClientUrl,
      pageTitle: page.title
    }));
    for (const batch of operation.stagedMathBatches || []) {
      const currentHtml = await getPageContent(store, page.id, true);
      const commands = batch.blocks.map((block) => ({
        target: findTargetForPlaceholder(currentHtml, block.probePlaceholder),
        action: "replace",
        content: block.replacementHtml
      }));
      await patchPage(store, page.id, validatePatchCommands(commands), []);
      const parts = batch.blocks.flatMap((block) => block.nativeMathParts);
      nativeMathStages.push(await applyNativeMath(oneNoteClientUrl, parts, { pageTitle: page.title }));
    }
    const readback = await waitForMarkdownPageReadback(page.id, operation.conversionStats.sourceMath, {
      oneNoteClientUrl,
      pageTitle: page.title
    });
    const savedStats = readback.savedStats;
    let layout = await inspectNativeMathLayout(oneNoteClientUrl, page.title);
    if (layout.layout?.compactableFormulaOnlyMathTextNodes) {
      await compactNativeMathLayout(oneNoteClientUrl, 200, page.title);
      layout = await inspectNativeMathLayout(oneNoteClientUrl, page.title);
    }
    if (layout.layout?.compactableFormulaOnlyMathTextNodes || (layout.layout?.maxFormulaFallbackBreaks || 0) > 1) {
      throw new Error("Markdown page verification failed: native equation fallback spacing remained oversized.");
    }
    return {
      applied: true,
      operation: "createMarkdownPage",
      page,
      conversionStats: operation.conversionStats,
      savedStats,
      nativeMathStages,
      nativeMathLayout: layout.layout
    };
  }
  if (operation.kind === "resumeMarkdownPage") {
    assertWritable(policy, operation.notebookId);
    const resolved = await resolvePageInNotebook(store, operation.notebookId, operation.pageId);
    const oneNoteClientUrl = resolved.page.links?.oneNoteClientUrl?.href;
    const nativeMathStages = [];
    if (operation.nativeMathParts.length || operation.parentOneNoteClientUrl) {
      nativeMathStages.push(await applyNativeMath(oneNoteClientUrl, operation.nativeMathParts, {
        parentOneNoteClientUrl: operation.parentOneNoteClientUrl,
        pageTitle: resolved.page.title
      }));
    }
    for (const batch of operation.stagedMathBatches || []) {
      const currentHtml = await getPageContent(store, operation.pageId, true);
      const commands = batch.blocks.map((block) => ({
        target: findTargetForPlaceholder(currentHtml, block.probePlaceholder),
        action: "replace",
        content: block.replacementHtml
      }));
      await patchPage(store, operation.pageId, validatePatchCommands(commands), []);
      const parts = batch.blocks.flatMap((block) => block.nativeMathParts);
      nativeMathStages.push(await applyNativeMath(oneNoteClientUrl, parts, { pageTitle: resolved.page.title }));
    }
    const readback = await waitForMarkdownPageReadback(operation.pageId, operation.expectedPageMath, {
      oneNoteClientUrl,
      pageTitle: resolved.page.title
    });
    const layout = await inspectNativeMathLayout(oneNoteClientUrl, resolved.page.title);
    if (layout.layout?.compactableFormulaOnlyMathTextNodes || (layout.layout?.maxFormulaFallbackBreaks || 0) > 1) {
      throw new Error("Resumed Markdown page verification failed: native equation fallback spacing remained oversized.");
    }
    return {
      applied: true,
      operation: "resumeMarkdownPage",
      pageId: operation.pageId,
      conversionStats: operation.conversionStats,
      savedStats: readback.savedStats,
      nativeMath: nativeMathStages[0] || { applied: false, replacements: 0 },
      nativeMathStages,
      nativeMathLayout: layout.layout
    };
  }
  if (operation.kind === "patchPage") {
    assertWritable(policy, operation.notebookId);
    const resolved = await resolvePageInNotebook(store, operation.notebookId, operation.pageId);
    await patchPage(store, operation.pageId, operation.commands, operation.imageParts);
    const nativeMath = await applyNativeMath(
      resolved.page.links?.oneNoteClientUrl?.href,
      operation.nativeMathParts,
      { pageTitle: resolved.page.title }
    );
    return { applied: true, operation: "patchPage", pageId: operation.pageId, nativeMath };
  }
  if (operation.kind === "compactMathLayout") {
    assertWritable(policy, operation.notebookId);
    const resolved = await resolvePageInNotebook(store, operation.notebookId, operation.pageId);
    const oneNoteClientUrl = resolved.page.links?.oneNoteClientUrl?.href;
    if (!oneNoteClientUrl) throw new Error("The approved page does not expose a OneNote desktop client URL.");
    const nativeMathLayout = await compactNativeMathLayout(oneNoteClientUrl, operation.limit, resolved.page.title);
    return {
      applied: true,
      operation: "compactMathLayout",
      pageId: operation.pageId,
      nativeMathLayout
    };
  }
  throw new Error(`Unsupported prepared write kind: ${operation.kind}`);
}

function objectSchema(properties, required = []) {
  return {
    type: "object",
    properties,
    required,
    additionalProperties: false
  };
}

function findTargetForPlaceholder(html, placeholder) {
  const index = String(html).indexOf(placeholder);
  if (index < 0) throw new Error(`Staged formula placeholder was not found during readback: ${placeholder}`);
  const ranges = [];
  const stack = [];
  for (const match of String(html).matchAll(/<\/?(p|li|h[1-6])\b([^>]*)>/gi)) {
    const closing = /^<\//.test(match[0]);
    const tag = match[1].toLowerCase();
    if (!closing) {
      const id = /\bid\s*=\s*["']([^"']+)["']/i.exec(match[2])?.[1];
      stack.push({ tag, id, contentStart: match.index + match[0].length });
      continue;
    }
    const stackIndex = stack.map((item) => item.tag).lastIndexOf(tag);
    if (stackIndex < 0) continue;
    const open = stack[stackIndex];
    stack.splice(stackIndex);
    if (open.id) ranges.push({ ...open, contentEnd: match.index });
  }
  const owner = ranges
    .filter((range) => range.contentStart <= index && range.contentEnd >= index)
    .sort((left, right) => (left.contentEnd - left.contentStart) - (right.contentEnd - right.contentStart))[0];
  if (!owner) throw new Error(`No generated text-block ID contains staged formula placeholder: ${placeholder}`);
  return owner.id;
}

async function waitForMarkdownPageReadback(pageId, expectedMath, localPage = {}, attempts = 10) {
  let last;
  for (let attempt = 1; attempt <= attempts; attempt += 1) {
    const savedHtml = await getPageContent(store, pageId, true);
    const remainingMarkers = savedHtml.match(/\[\[ONENOTE_(?:NATIVE|STAGED)_MATH_[0-9a-f-]{36}\]\]/gi)?.length || 0;
    const savedStats = inspectSavedHtml(savedHtml);
    last = { remainingMarkers, savedStats, mathVerificationSource: "graph" };
    if (!remainingMarkers && !savedStats.mathErrors.length && savedStats.math === expectedMath) {
      return last;
    }
    if (!remainingMarkers && !savedStats.mathErrors.length && localPage.oneNoteClientUrl && localPage.pageTitle) {
      try {
        const local = await readNativeOneNotePageXml(localPage.oneNoteClientUrl, localPage.pageTitle);
        const localExport = await convertNativeOneNoteXmlToMarkdown(local.pageXml, { title: localPage.pageTitle });
        last.localSavedStats = {
          math: localExport.stats.sourceMath,
          inlineMath: localExport.stats.sourceInlineMath,
          blockMath: localExport.stats.sourceDisplayMath,
          listItems: localExport.stats.listItems,
          preformatted: localExport.stats.preformatted,
          orderingSource: localExport.stats.orderingSource
        };
        if (last.localSavedStats.math === expectedMath) {
          last.mathVerificationSource = "localOneNoteXml";
          return last;
        }
      } catch (error) {
        last.localReadbackError = error.message;
      }
    }
    if (attempt < attempts) await new Promise((resolve) => setTimeout(resolve, 3000));
  }
  const localMath = last.localSavedStats?.math ?? "unavailable";
  throw new Error(
    `Markdown page verification failed after waiting for OneNote/Graph sync: expected math=${expectedMath}, Graph math=${last.savedStats.math}, local math=${localMath}, remaining markers=${last.remainingMarkers}, math errors=${last.savedStats.mathErrors.length}.`
  );
}

function imagePartsSchema() {
  return {
    type: "array",
    maxItems: 5,
    items: {
      type: "object",
      properties: {
        name: { type: "string", minLength: 1, maxLength: 64 },
        mimeType: { type: "string", pattern: "^image/" },
        base64: { type: "string", minLength: 4 }
      },
      required: ["name", "mimeType", "base64"],
      additionalProperties: false
    }
  };
}

function nativeMathPartsSchema() {
  return {
    type: "array",
    maxItems: 200,
    items: {
      type: "object",
      properties: {
        marker: { type: "string", minLength: 1 },
        mathml: { type: "string", minLength: 1 },
        altText: { type: "string" }
      },
      required: ["marker", "mathml"],
      additionalProperties: false
    }
  };
}

function asToolResult(value) {
  const text = typeof value === "string" ? value : JSON.stringify(value, null, 2);
  return {
    content: [{ type: "text", text }],
    structuredContent: typeof value === "object" && value !== null ? value : { value }
  };
}

function asToolError(error) {
  return {
    content: [{ type: "text", text: error.message || String(error) }],
    isError: true
  };
}

function send(message) {
  process.stdout.write(`${JSON.stringify(message)}\n`);
}

async function handle(request) {
  if (request.method === "initialize") {
    return {
      protocolVersion: "2025-06-18",
      capabilities: { tools: { listChanged: false } },
      serverInfo: { name: "onenote-codex", version: runtimeVersion }
    };
  }
  if (request.method === "ping") {
    return {};
  }
  if (request.method === "tools/list") {
    return { tools };
  }
  if (request.method === "tools/call") {
    try {
      return asToolResult(await callTool(request.params?.name, request.params?.arguments || {}));
    } catch (error) {
      return asToolError(error);
    }
  }
  throw jsonRpcError(-32601, `Method not found: ${request.method}`);
}

function jsonRpcError(code, message) {
  const error = new Error(message);
  error.jsonRpcCode = code;
  return error;
}

let buffer = "";
process.stdin.setEncoding("utf8");
process.stdin.on("data", (chunk) => {
  buffer += chunk;
  let newline;
  while ((newline = buffer.indexOf("\n")) !== -1) {
    const line = buffer.slice(0, newline).trim();
    buffer = buffer.slice(newline + 1);
    if (line) void dispatchLine(line);
  }
});

async function dispatchLine(line) {
  let request;
  try {
    request = JSON.parse(line);
  } catch {
    send({ jsonrpc: "2.0", error: { code: -32700, message: "Parse error" } });
    return;
  }
  if (!request.id && request.method?.startsWith("notifications/")) {
    return;
  }
  try {
    const result = await handle(request);
    if (request.id !== undefined) {
      send({ jsonrpc: "2.0", id: request.id, result });
    }
  } catch (error) {
    if (request.id !== undefined) {
      send({
        jsonrpc: "2.0",
        id: request.id,
        error: {
          code: error.jsonRpcCode || -32603,
          message: error.message || String(error)
        }
      });
    }
  }
}
