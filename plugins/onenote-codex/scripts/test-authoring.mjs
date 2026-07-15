import assert from "node:assert/strict";
import {
  buildRichContent,
  inspectSavedHtml,
  mathml,
  table,
  validateNativeMathParts
} from "./lib/authoring.mjs";
import { validateImageParts } from "./lib/html.mjs";
import { multipartForm } from "./lib/graph.mjs";

const document = {
  title: "Rich content test",
  blocks: [
    {
      type: "paragraph",
      runs: [
        { text: "Einstein's relation " },
        { mathml: "<mi>E</mi><mo>=</mo><mi>m</mi><msup><mi>c</mi><mn>2</mn></msup>", altText: "E equals m c squared" },
        { text: " is explained by " },
        { link: { text: "this reference", href: "https://example.com/a?x=1&y=2" } },
        { text: "." }
      ]
    },
    { type: "table", headers: ["Symbol", "Meaning"], rows: [[{ runs: [{ mathml: "<mi>E</mi>" }] }, "energy"]] },
    { type: "image", src: "name:figure-1", alt: "A figure", width: 320 }
  ]
};

const result = buildRichContent(document);
assert.match(result.htmlBody, /relation <span style="font-family:'Cambria Math'">&#8203;\[\[ONENOTE_NATIVE_MATH_[0-9a-f-]{36}\]\]&#8203;<\/span>/);
assert.equal(result.nativeMathParts.length, 2);
assert.match(result.nativeMathParts[0].mathml, /<msup>/);
assert.match(result.htmlBody, /href="https:\/\/example\.com\/a\?x=1&amp;y=2"/);
assert.equal(result.stats.inlineMath, 0);
assert.equal(result.stats.blockMath, 2);
assert.equal(result.stats.tables, 1);
assert.equal(result.stats.borderedTables, 1);
assert.match(result.htmlBody, /<table border="1">/);
assert.doesNotMatch(result.htmlBody, /style="[^"]*border:/);
assert.equal(result.stats.images, 1);
assert.equal(result.stats.hyperlinks, 1);
assert.equal(inspectSavedHtml(result.htmlBody).mathErrors.length, 0);
const brokenFormulaTable = inspectSavedHtml(
  '<table border="0"><tr><td><math><mi>x</mi></math></td><td>\uFFFC<br /></td></tr></table>'
);
assert.equal(brokenFormulaTable.splitFormulaTables, 1);
assert.match(brokenFormulaTable.mathErrors[0].message, /split across a multi-cell table/);
const fallbackFormula = inspectSavedHtml('<p><span style="font-family:\'Cambria Math\'">x + y</span></p>');
assert.equal(fallbackFormula.formulaFallbackSpans, 1);
assert.match(fallbackFormula.mathErrors[0].message, /fallback text remained/);
const savedNativeFormula = inspectSavedHtml(
  '<p><span style="font-family:\'Cambria Math\'"><math><mi>x</mi></math></span></p>'
);
assert.equal(savedNativeFormula.formulaFallbackSpans, 0);
assert.equal(savedNativeFormula.mathErrors.length, 0);
const serializedNativeFormula = inspectSavedHtml(
  '<p><span style="font-family:Cambria Math">&#160;</span><math><mi>x</mi></math></p>'
);
assert.equal(serializedNativeFormula.formulaFallbackSpans, 0);
assert.equal(serializedNativeFormula.mathErrors.length, 0);
const normalizedMath = validateNativeMathParts(result.nativeMathParts, [result.htmlBody]);
assert.equal(normalizedMath.length, 2);
assert.match(normalizedMath[0].mathml, /^<math[^>]*><mrow>/);
const compactWhitespaceMath = validateNativeMathParts([{
  marker: "[[ONENOTE_NATIVE_MATH_00000000-0000-4000-8000-000000000099]]",
  mathml: "<mrow>\n  <mi>x</mi>\n  <mo>+</mo>\n  <mn>1</mn>\n</mrow>"
}], ["<p>[[ONENOTE_NATIVE_MATH_00000000-0000-4000-8000-000000000099]]</p>"]);
assert.doesNotMatch(compactWhitespaceMath[0].mathml, />\s+</);
assert.doesNotMatch(compactWhitespaceMath[0].mathml, /<mrow><mrow>/);
const groupedArguments = validateNativeMathParts([{
  marker: "[[ONENOTE_NATIVE_MATH_00000000-0000-4000-8000-000000000100]]",
  mathml: "<mrow><mo>(</mo><mi>X</mi><mi>Z</mi><mo>,</mo><mi>X</mi><mo>)</mo></mrow>"
}], ["<p>[[ONENOTE_NATIVE_MATH_00000000-0000-4000-8000-000000000100]]</p>"]);
assert.match(groupedArguments[0].mathml, /<mrow><mo>\(<\/mo><mrow><mi>X<\/mi><mo>&#x2062;<\/mo><mi>Z<\/mi><\/mrow><mo>,<\/mo><mrow><mi>X<\/mi><\/mrow><mo>\)<\/mo><\/mrow>/);
const splitMarkers = [
  {
    marker: "[[ONENOTE_NATIVE_MATH_00000000-0000-4000-8000-000000000101]]",
    mathml: "<mi>x</mi>"
  },
  {
    marker: "[[ONENOTE_NATIVE_MATH_00000000-0000-4000-8000-000000000102]]",
    mathml: "<mi>y</mi>"
  }
];
assert.throws(
  () => validateNativeMathParts(splitMarkers, [
    `<table border="0"><tr><td>${splitMarkers[0].marker}</td><td>${splitMarkers[1].marker}</td></tr></table>`
  ]),
  /Do not split one native equation across multiple cells/
);
assert.throws(
  () => validateNativeMathParts([], ['<p><math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math></p>']),
  /Raw MathML/
);
const recoveryMarker = "[[ONENOTE_NATIVE_MATH_00000000-0000-4000-8000-000000000099]]";
assert.equal(validateNativeMathParts([{
  marker: recoveryMarker,
  mathml: "<mi>y</mi>"
}], [`<p><math xmlns="http://www.w3.org/1998/Math/MathML"><mi>x</mi></math>${recoveryMarker}</p>`], {
  allowExistingMath: true
}).length, 1);
assert.throws(() => mathml("<mfrac><mi>x</mi></mfrac>"), /needs 2 element children/);
assert.throws(() => table([], [["a"], ["b", "c"]]), /same non-zero number/);

const manyParts = Array.from({ length: 200 }, (_, index) => ({
  marker: `[[ONENOTE_NATIVE_MATH_00000000-0000-4000-8000-${String(index).padStart(12, "0")}]]`,
  mathml: `<mi>x</mi><mo>=</mo><mn>${index}</mn>`
}));
const manyHtml = manyParts.map((part) => `<p>${part.marker}</p>`).join("");
assert.equal(validateNativeMathParts(manyParts, [manyHtml]).length, 200);
assert.throws(
  () => validateNativeMathParts([...manyParts, {
    marker: "[[ONENOTE_NATIVE_MATH_00000000-0000-4000-8000-000000000200]]",
    mathml: "<mi>x</mi>"
  }], [manyHtml]),
  /at most 200 items/
);

const tinyPng = Buffer.from("not-a-real-image-but-valid-binary").toString("base64");
assert.equal(validateImageParts(
  [{ name: "figure-1", mimeType: "image/png", base64: tinyPng }],
  [result.htmlBody]
).length, 1);
assert.throws(() => validateImageParts([], [result.htmlBody]), /missing image part/);

const multipart = multipartForm("Presentation", "<html></html>", "text/html", [
  { name: "figure-1", mimeType: "image/png", base64: tinyPng }
]);
assert.deepEqual(Array.from(multipart.keys()), ["Presentation", "figure-1"]);

console.log("authoring tests passed");
