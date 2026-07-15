import { spawn } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const scriptPath = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  "..",
  "onenote-native-math.ps1"
);

export async function probeNativeMath() {
  return runHelper({ mode: "probe" }, 30000);
}

export async function inspectNativeMathLayout(oneNoteClientUrl, pageTitle) {
  return runHelper({ mode: "inspectLayout", oneNoteClientUrl, pageTitle }, 90000);
}

export async function readNativeOneNotePageXml(oneNoteClientUrl, pageTitle) {
  return runHelper({ mode: "getPageXml", oneNoteClientUrl, pageTitle }, 90000);
}

export async function compactNativeMathLayout(oneNoteClientUrl, limit = 5000, pageTitle) {
  return runHelper({ mode: "compactLayout", oneNoteClientUrl, limit, pageTitle }, 180000);
}

export async function applyNativeMath(oneNoteClientUrl, nativeMathParts, options = {}) {
  if (!nativeMathParts?.length && !options.parentOneNoteClientUrl) {
    return { applied: false, replacements: 0, hierarchy: { applied: false } };
  }
  const timeoutMs = Math.min(
    300000,
    // The PowerShell helper allows at least 180 seconds for a freshly patched
    // marker to appear in the local OneNote cache. Keep the parent process
    // alive longer than that synchronization window.
    Math.max(210000, 60000 + (nativeMathParts.length * 1500))
  );
  const applied = await runHelper({
    mode: "apply",
    oneNoteClientUrl,
    nativeMathParts: nativeMathParts || [],
    parentOneNoteClientUrl: options.parentOneNoteClientUrl,
    pageTitle: options.pageTitle
  }, timeoutMs);
  if (!nativeMathParts?.length) return applied;

  const inspection = await inspectNativeMathLayout(oneNoteClientUrl, options.pageTitle);
  const bloatedFormulaNodes = inspection.layout?.compactableFormulaOnlyMathTextNodes || 0;
  if (!bloatedFormulaNodes) {
    return { ...applied, nativeMathLayout: inspection.layout };
  }
  const compacted = await compactNativeMathLayout(
    oneNoteClientUrl,
    Math.max(1, inspection.layout?.formulaOnlyMathTextNodes || bloatedFormulaNodes),
    options.pageTitle
  );
  return { ...applied, nativeMathLayout: compacted.after, layoutRepair: compacted };
}

function runHelper(payload, timeoutMs) {
  return new Promise((resolve, reject) => {
    const child = spawn("powershell.exe", [
      "-NoProfile",
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      scriptPath
    ], {
      windowsHide: true,
      stdio: ["pipe", "pipe", "pipe"]
    });
    let stdout = "";
    let stderr = "";
    const timer = setTimeout(() => {
      child.kill();
      reject(new Error("Timed out while converting formula markers with the local OneNote API."));
    }, timeoutMs);
    child.stdout.setEncoding("utf8");
    child.stderr.setEncoding("utf8");
    child.stdout.on("data", (chunk) => { stdout += chunk; });
    child.stderr.on("data", (chunk) => { stderr += chunk; });
    child.on("error", (error) => {
      clearTimeout(timer);
      reject(new Error(`Unable to start the local OneNote formula helper: ${error.message}`));
    });
    child.on("close", (code) => {
      clearTimeout(timer);
      if (code !== 0) {
        reject(new Error(`Local OneNote formula helper failed (${code}): ${(stderr || stdout).trim()}`));
        return;
      }
      try {
        resolve(JSON.parse(stdout.trim()));
      } catch {
        reject(new Error(`Local OneNote formula helper returned invalid JSON: ${stdout.trim()}`));
      }
    });
    child.stdin.end(JSON.stringify(payload));
  });
}
