import { getAccessToken } from "./auth.mjs";

const GRAPH_ROOT = "https://graph.microsoft.com/v1.0";

export async function graphJson(store, path, options = {}) {
  const response = await graphFetch(store, path, {
    ...options,
    headers: {
      accept: "application/json",
      ...(options.headers || {})
    }
  });
  if (response.status === 204) return null;
  return response.json();
}

export async function graphText(store, path, options = {}) {
  const response = await graphFetch(store, path, {
    ...options,
    headers: {
      accept: "text/html",
      ...(options.headers || {})
    }
  });
  return response.text();
}

export async function graphFetch(store, path, options = {}) {
  const token = await getAccessToken(store);
  const url = path.startsWith("https://") ? path : `${GRAPH_ROOT}${path}`;
  const response = await fetch(url, {
    ...options,
    headers: {
      authorization: `Bearer ${token}`,
      ...(options.headers || {})
    }
  });
  if (!response.ok) {
    let detail = "";
    try {
      const body = await response.text();
      detail = body ? `: ${body.slice(0, 800)}` : "";
    } catch {
    }
    throw new Error(`Microsoft Graph request failed (${response.status})${detail}`);
  }
  return response;
}

export async function graphList(store, initialPath, itemLimit = 100) {
  let path = initialPath;
  const items = [];
  while (path && items.length < itemLimit) {
    const page = await graphJson(store, path);
    items.push(...(page.value || []));
    path = page["@odata.nextLink"] || null;
  }
  return items.slice(0, itemLimit);
}

export async function getNotebook(store, notebookId) {
  return graphJson(store, `/me/onenote/notebooks/${encodeURIComponent(notebookId)}`);
}

export async function listAllNotebooks(store) {
  return graphList(
    store,
    "/me/onenote/notebooks?$select=id,displayName,self,lastModifiedDateTime&$top=100",
    500
  );
}

export async function listSections(store, notebookId) {
  return graphList(
    store,
    `/me/onenote/notebooks/${encodeURIComponent(notebookId)}/sections?$select=id,displayName,self,lastModifiedDateTime&$top=100`,
    500
  );
}

export async function listPagesInSection(store, sectionId, limit = 100) {
  const top = Math.min(Math.max(Number(limit) || 20, 1), 100);
  return graphList(
    store,
    `/me/onenote/sections/${encodeURIComponent(sectionId)}/pages?pagelevel=true&$select=id,title,self,contentUrl,lastModifiedDateTime,links,level,order&$top=${top}`,
    top
  );
}

export async function resolvePageInNotebook(store, notebookId, pageId) {
  const sections = await listSections(store, notebookId);
  for (const section of sections) {
    const pages = await listPagesInSection(store, section.id, 100);
    const match = pages.find((page) => page.id === pageId);
    if (match) {
      return { page: match, section };
    }
  }
  throw new Error("Page was not found inside the allowed notebook.");
}

export async function getPageContent(store, pageId, includeIds = true) {
  const query = includeIds ? "?includeIDs=true" : "";
  return graphText(store, `/me/onenote/pages/${encodeURIComponent(pageId)}/content${query}`);
}

export async function createPage(store, sectionId, html, imageParts = []) {
  if (imageParts.length) {
    const form = multipartForm("Presentation", html, "text/html; charset=utf-8", imageParts);
    return graphJson(store, `/me/onenote/sections/${encodeURIComponent(sectionId)}/pages`, {
      method: "POST",
      body: form
    });
  }
  return graphJson(store, `/me/onenote/sections/${encodeURIComponent(sectionId)}/pages`, {
    method: "POST",
    headers: { "content-type": "text/html" },
    body: html
  });
}

export async function patchPage(store, pageId, commands, imageParts = []) {
  if (imageParts.length) {
    const form = multipartForm("Commands", JSON.stringify(commands), "application/json", imageParts);
    return graphJson(store, `/me/onenote/pages/${encodeURIComponent(pageId)}/content`, {
      method: "PATCH",
      body: form
    });
  }
  return graphJson(store, `/me/onenote/pages/${encodeURIComponent(pageId)}/content`, {
    method: "PATCH",
    headers: { "content-type": "application/json" },
    body: JSON.stringify(commands)
  });
}

export function multipartForm(primaryName, primaryBody, primaryType, imageParts) {
  const form = new FormData();
  form.append(primaryName, new Blob([primaryBody], { type: primaryType }));
  for (const part of imageParts) {
    form.append(part.name, new Blob([Buffer.from(part.base64, "base64")], { type: part.mimeType }), part.name);
  }
  return form;
}
