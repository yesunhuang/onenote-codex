import { readJson, writeJson } from "./storage.mjs";

const DEFAULT_TENANT = "common";
const DEFAULT_SCOPES = ["Notes.ReadWrite", "offline_access"];

function formBody(fields) {
  const body = new URLSearchParams();
  for (const [key, value] of Object.entries(fields)) {
    if (Array.isArray(value)) {
      body.set(key, value.join(" "));
    } else if (value !== undefined && value !== null) {
      body.set(key, String(value));
    }
  }
  return body;
}

export async function loadConfig(store) {
  const config = await readJson(store.configPath, {});
  const clientId = process.env.ONENOTE_CODEX_CLIENT_ID || config.clientId;
  const tenant = process.env.ONENOTE_CODEX_TENANT || config.tenant || DEFAULT_TENANT;
  const scopesText = process.env.ONENOTE_CODEX_SCOPES || config.scopes?.join?.(" ") || DEFAULT_SCOPES.join(" ");
  const scopes = scopesText.split(/\s+/).filter(Boolean);
  return { clientId, tenant, scopes };
}

export async function saveConfig(store, config) {
  await writeJson(store.configPath, {
    clientId: config.clientId,
    tenant: config.tenant || DEFAULT_TENANT,
    scopes: config.scopes || DEFAULT_SCOPES
  });
}

export async function beginDeviceCode(store) {
  const config = await loadConfig(store);
  if (!config.clientId) {
    throw new Error("Missing Microsoft app client ID. Run scripts/configure-onenote.ps1 or set ONENOTE_CODEX_CLIENT_ID.");
  }
  const endpoint = `https://login.microsoftonline.com/${encodeURIComponent(config.tenant)}/oauth2/v2.0/devicecode`;
  const response = await fetch(endpoint, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: formBody({ client_id: config.clientId, scope: config.scopes })
  });
  const result = await response.json();
  if (!response.ok) {
    throw new Error(result.error_description || result.error || `Device code request failed with ${response.status}`);
  }
  const pending = {
    tenant: config.tenant,
    clientId: config.clientId,
    scopes: config.scopes,
    deviceCode: result.device_code,
    userCode: result.user_code,
    verificationUri: result.verification_uri,
    message: result.message,
    intervalSeconds: result.interval || 5,
    expiresAt: Date.now() + (result.expires_in || 900) * 1000
  };
  await writeJson(store.pendingAuthPath, pending);
  return {
    userCode: pending.userCode,
    verificationUri: pending.verificationUri,
    message: pending.message,
    expiresAt: new Date(pending.expiresAt).toISOString()
  };
}

export async function completeDeviceCode(store, timeoutSeconds = 60) {
  const pending = await readJson(store.pendingAuthPath, null);
  if (!pending) {
    throw new Error("No pending device login. Start with onenote_auth_begin or run configure-onenote.ps1.");
  }
  const deadline = Math.min(Date.now() + Math.max(1, timeoutSeconds) * 1000, pending.expiresAt);
  let lastError = null;
  while (Date.now() <= deadline) {
    const token = await pollDeviceToken(pending);
    if (token.ok) {
      await writeToken(store, token.value);
      return {
        authenticated: true,
        expiresAt: new Date(token.value.expiresAt).toISOString(),
        scopes: token.value.scope?.split(/\s+/).filter(Boolean) || pending.scopes
      };
    }
    lastError = token.error;
    if (!token.retry) break;
    await sleep(Math.max(1, pending.intervalSeconds) * 1000);
  }
  return {
    authenticated: false,
    pending: lastError === "authorization_pending",
    error: lastError || "timeout"
  };
}

async function pollDeviceToken(pending) {
  const endpoint = `https://login.microsoftonline.com/${encodeURIComponent(pending.tenant)}/oauth2/v2.0/token`;
  const response = await fetch(endpoint, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: formBody({
      grant_type: "urn:ietf:params:oauth:grant-type:device_code",
      client_id: pending.clientId,
      device_code: pending.deviceCode
    })
  });
  const result = await response.json();
  if (response.ok) {
    return { ok: true, value: tokenWithExpiry(result, pending.tenant, pending.clientId) };
  }
  const retry = result.error === "authorization_pending" || result.error === "slow_down";
  return { ok: false, retry, error: result.error_description || result.error || `HTTP ${response.status}` };
}

export async function getAccessToken(store) {
  const config = await loadConfig(store);
  let token = await readJson(store.tokenPath, null);
  if (token?.accessToken && token.expiresAt && Date.now() < token.expiresAt - 300000) {
    return token.accessToken;
  }
  if (token?.refreshToken) {
    token = await refreshAccessToken(store, token, config);
    return token.accessToken;
  }
  throw new Error("OneNote is not authenticated. Run scripts/configure-onenote.ps1 or use onenote_auth_begin.");
}

async function refreshAccessToken(store, token, config) {
  const tenant = token.tenant || config.tenant || DEFAULT_TENANT;
  const clientId = token.clientId || config.clientId;
  const endpoint = `https://login.microsoftonline.com/${encodeURIComponent(tenant)}/oauth2/v2.0/token`;
  const response = await fetch(endpoint, {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded" },
    body: formBody({
      grant_type: "refresh_token",
      client_id: clientId,
      refresh_token: token.refreshToken,
      scope: config.scopes
    })
  });
  const result = await response.json();
  if (!response.ok) {
    throw new Error(result.error_description || result.error || `Refresh token failed with ${response.status}`);
  }
  const updated = tokenWithExpiry(result, tenant, clientId, token.refreshToken);
  await writeToken(store, updated);
  return updated;
}

async function writeToken(store, token) {
  await writeJson(store.tokenPath, token);
}

function tokenWithExpiry(result, tenant, clientId, fallbackRefreshToken = null) {
  return {
    tokenType: result.token_type,
    scope: result.scope,
    accessToken: result.access_token,
    refreshToken: result.refresh_token || fallbackRefreshToken,
    expiresAt: Date.now() + Math.max(60, result.expires_in || 3600) * 1000,
    tenant,
    clientId
  };
}

function sleep(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}
