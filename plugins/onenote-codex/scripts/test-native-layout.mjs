import assert from "node:assert/strict";
import { spawn } from "node:child_process";
import path from "node:path";
import { fileURLToPath } from "node:url";

const scriptPath = path.join(path.dirname(fileURLToPath(import.meta.url)), "onenote-native-math.ps1");
const math = '<!--[if mathML]><math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math><![endif]-->';
const pageXml = `<?xml version="1.0"?>
<one:Page xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote">
  <one:Outline><one:OEChildren>
    <one:OE><one:T><![CDATA[<span><br/><br/></span>${math}]]></one:T></one:OE>
    <one:OE><one:T><![CDATA[<span>&nbsp;</span>${math}]]></one:T></one:OE>
    <one:OE><one:T><![CDATA[<span><br/></span>${math}]]></one:T></one:OE>
  </one:OEChildren></one:Outline>
</one:Page>`;

const result = await runHelper({ mode: "inspectXml", pageXml });
assert.equal(result.mathTextNodes, 3);
assert.equal(result.nativeMathObjects, 3);
assert.equal(result.formulaOnlyMathTextNodes, 3);
assert.equal(result.anchoredFormulaOnlyMathTextNodes, 1);
assert.equal(result.maxFormulaFallbackBreaks, 2);
assert.equal(result.totalFormulaFallbackBreaks, 3);
assert.equal(result.compactableFormulaOnlyMathTextNodes, 1);

const compacted = await runHelper({
  mode: "compactString",
  content: `<span><br/><br/></span>${math}`,
});
assert.equal(compacted.content, math);
assert.doesNotMatch(compacted.content, /<br|nbsp/i);

const plan = await runHelper({ mode: "planCompactXml", pageXml, limit: 1 });
assert.equal(plan.requestedLimit, 1);
assert.equal(plan.requiredLimit, 3);
assert.equal(plan.safe, false);
assert.equal(plan.formulaOnlyMathTextNodes, 3);
assert.equal(plan.compactableFormulaOnlyMathTextNodes, 1);
assert.equal(plan.selected, 0);
const atomicPlan = await runHelper({ mode: "planCompactXml", pageXml, limit: 3 });
assert.equal(atomicPlan.safe, true);
assert.equal(atomicPlan.selected, 3);
console.log("native layout tests passed");

function runHelper(payload) {
  return new Promise((resolve, reject) => {
    const child = spawn("powershell.exe", [
      "-NoProfile",
      "-ExecutionPolicy",
      "Bypass",
      "-File",
      scriptPath,
    ], { windowsHide: true, stdio: ["pipe", "pipe", "pipe"] });
    let stdout = "";
    let stderr = "";
    child.stdout.setEncoding("utf8");
    child.stderr.setEncoding("utf8");
    child.stdout.on("data", (chunk) => { stdout += chunk; });
    child.stderr.on("data", (chunk) => { stderr += chunk; });
    child.on("error", reject);
    child.on("close", (code) => {
      if (code !== 0) {
        reject(new Error(stderr || stdout));
        return;
      }
      resolve(JSON.parse(stdout.trim()));
    });
    child.stdin.end(JSON.stringify(payload));
  });
}
