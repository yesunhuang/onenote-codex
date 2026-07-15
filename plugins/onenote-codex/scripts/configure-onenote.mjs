import { createInterface } from "node:readline/promises";
import { stdin as input, stdout as output } from "node:process";
import { beginDeviceCode, completeDeviceCode, loadConfig, saveConfig } from "./lib/auth.mjs";
import { listAllNotebooks } from "./lib/graph.mjs";
import { normalizePolicy, savePolicy } from "./lib/policy.mjs";
import { createStore, pluginRootFromModule } from "./lib/storage.mjs";
import { clearPreparedWrites } from "./lib/writes.mjs";

const pluginRoot = pluginRootFromModule(import.meta.url);
const store = createStore(pluginRoot);
const rl = createInterface({ input, output });

try {
  console.log("OneNote Codex configuration");
  console.log(`Runtime data: ${store.dataDir}`);

  const current = await loadConfig(store);
  const clientId = await askDefault("Microsoft Application (client) ID", current.clientId || "");
  if (!clientId) {
    throw new Error("A client ID is required.");
  }
  const tenant = await askDefault("Tenant", current.tenant || "common");
  const scopesText = await askDefault("Scopes", (current.scopes || ["Notes.ReadWrite", "offline_access"]).join(" "));
  await saveConfig(store, {
    clientId,
    tenant: tenant || "common",
    scopes: scopesText.split(/\s+/).filter(Boolean)
  });

  const login = await beginDeviceCode(store);
  console.log("");
  console.log(login.message || `Open ${login.verificationUri} and enter code ${login.userCode}`);
  await rl.question("Press Enter after signing in...");

  const auth = await completeDeviceCode(store, 180);
  if (!auth.authenticated) {
    throw new Error(`Authentication did not complete: ${auth.error || "timeout"}`);
  }
  console.log("Authentication complete.");

  const notebooks = await listAllNotebooks(store);
  if (!notebooks.length) {
    console.log("No notebooks were returned by Microsoft Graph.");
    process.exit(0);
  }

  console.log("");
  console.log("Available notebooks:");
  notebooks.forEach((notebook, index) => {
    console.log(`${index + 1}. ${notebook.displayName} (${notebook.id})`);
  });
  console.log("");
  console.log("Use comma-separated numbers. Write access also grants read access. Deny wins over both.");

  const readNumbers = parseNumberList(await rl.question("Read notebooks: "), notebooks.length);
  const writeNumbers = parseNumberList(await rl.question("Write notebooks: "), notebooks.length);
  const denyNumbers = parseNumberList(await rl.question("Private/deny notebooks: "), notebooks.length);

  const read = indexesToIds(readNumbers, notebooks);
  const write = indexesToIds(writeNumbers, notebooks);
  const deny = indexesToIds(denyNumbers, notebooks);
  const policy = normalizePolicy({
    read: Array.from(new Set([...read, ...write])),
    write,
    deny
  });
  await savePolicy(store, policy);
  await clearPreparedWrites(store);

  console.log("");
  console.log("Saved OneNote access policy:");
  console.log(`Read: ${policy.read.length}`);
  console.log(`Write: ${policy.write.length}`);
  console.log(`Deny: ${policy.deny.length}`);
  console.log("The MCP server will not return unapproved notebook names.");
} finally {
  rl.close();
}

async function askDefault(label, defaultValue) {
  const suffix = defaultValue ? ` [${defaultValue}]` : "";
  const answer = await rl.question(`${label}${suffix}: `);
  return answer.trim() || defaultValue;
}

function parseNumberList(text, max) {
  if (!text.trim()) return [];
  return Array.from(new Set(text.split(/[,\s]+/)
    .map((part) => Number(part.trim()))
    .filter((number) => Number.isInteger(number) && number >= 1 && number <= max)));
}

function indexesToIds(indexes, notebooks) {
  return indexes.map((index) => notebooks[index - 1].id);
}
