import assert from "node:assert/strict";

import { convertMarkdownToOneNote } from "./build-onenote-markdown.mjs";
import {
  convertNativeOneNoteXmlToMarkdown,
  convertOneNoteHtmlToMarkdown,
  normalizeOneNoteHtmlForMarkdown
} from "./lib/markdown-export.mjs";

const sourceHtml = `<!doctype html><html><head><title>Ignored title</title></head><body>
<div id="page" style="position:absolute;left:48px;top:90px;width:700px">
<p id="p1" style="margin-top:0pt;margin-bottom:0pt"><span lang="zh-CN" style="font-family:Cambria Math">Inline </span><math display="block"><semantics><mi>x</mi><annotation encoding="application/x-tex">x</annotation></semantics></math> formula.</p>
<math display="block"><semantics><mrow><mi>y</mi><mo>=</mo><mn>2</mn></mrow><annotation encoding="application/x-tex">y=2</annotation></semantics></math>
<ol id="ol1"><li id="li1">A list item with <math display="block"><semantics><mi>z</mi><annotation encoding="application/x-tex">z</annotation></semantics></math>.</li></ol>
<p><span xml:lang="en-US">Generated language metadata.</span>\uFFFC</p>
</div></body></html>`;

const normalized = normalizeOneNoteHtmlForMarkdown(sourceHtml);
assert.equal(normalized.stats.sourceMath, 3);
assert.equal(normalized.stats.sourceInlineMath, 2);
assert.equal(normalized.stats.sourceDisplayMath, 1);
assert.doesNotMatch(normalized.html, /\bid=/i);
assert.doesNotMatch(normalized.html, /Cambria Math/i);
assert.doesNotMatch(normalized.html, /position\s*:/i);
assert.doesNotMatch(normalized.html, /(?:xml:)?lang\s*=/i);
assert.doesNotMatch(normalized.html, /\uFFFC/);

const exported = convertOneNoteHtmlToMarkdown(sourceHtml, { title: "Roundtrip" });
assert.equal(exported.stats.markdownMath, 3);
assert.match(exported.markdown, /Inline \$x\$ formula\./);
assert.match(exported.markdown, /\$\$\s*y ?= ?2\s*\$\$/s);
assert.match(exported.markdown, /list item with \$z\$/i);
assert.doesNotMatch(exported.markdown, /<math\b|Cambria Math|\bid=/i);
assert.doesNotMatch(exported.markdown, /(?:xml:)?lang\s*=|\uFFFC/i);

const imported = convertMarkdownToOneNote(exported.markdown, { title: "Roundtrip" });
assert.equal(imported.stats.sourceMath, 3);
assert.equal(imported.stats.nativeMathObjects, 3);
assert.equal(imported.nativeMathParts.length, 3);
assert.equal(imported.stagedMathBatches.length, 0);
assert.equal(imported.nativeMathParts.filter((part) => part.altText).length, 3);
assert.equal(imported.htmlBody.match(/ONENOTE_NATIVE_MATH/g)?.length, 3);

const groupedFunction = convertMarkdownToOneNote(
  "$\\operatorname{combine}\\left(a b, c\\right)$",
  { title: "Grouped function arguments" }
);
assert.equal(groupedFunction.nativeMathParts.length, 1);
assert.match(groupedFunction.nativeMathParts[0].mathml, /<mo>&#x2062;<\/mo>/);
assert.match(
  groupedFunction.nativeMathParts[0].mathml,
  /<mo>\(<\/mo><mrow>[\s\S]*a[\s\S]*b[\s\S]*<\/mrow><mo>,<\/mo><mrow>[\s\S]*c[\s\S]*<\/mrow><mo>\)<\/mo>/
);

const orphanedListHtml = `<html><body><ol>
<li style="list-style-type:lower-roman">First condition</li>
<math display="block"><semantics><mi>a</mi><annotation encoding="application/x-tex">a</annotation></semantics></math>
<p>First explanation.</p>
<li style="list-style-type:lower-roman">Second condition</li>
<math display="block"><semantics><mi>b</mi><annotation encoding="application/x-tex">b</annotation></semantics></math>
</ol></body></html>`;
const repairedList = convertOneNoteHtmlToMarkdown(orphanedListHtml);
assert.equal(repairedList.stats.repairedListOrphans, 2);
assert.equal(repairedList.stats.markdownMath, 2);
assert.equal(repairedList.stats.recompiledListItems, 2);
assert.equal(repairedList.stats.flattenedListIndentation, true);
const repairedListImport = convertMarkdownToOneNote(repairedList.markdown, { title: "List repair" });
assert.equal(repairedListImport.htmlBody.match(/<li\b/g)?.length, 2);
const repairedSequence = [
  repairedListImport.htmlBody.indexOf("First condition"),
  repairedListImport.htmlBody.indexOf(repairedListImport.nativeMathParts[0].marker),
  repairedListImport.htmlBody.indexOf("First explanation"),
  repairedListImport.htmlBody.indexOf("Second condition"),
  repairedListImport.htmlBody.indexOf(repairedListImport.nativeMathParts[1].marker)
];
assert.ok(repairedSequence.every((position) => position >= 0));
assert.deepEqual(repairedSequence, [...repairedSequence].sort((left, right) => left - right));

const localOrderedXml = `<?xml version="1.0"?>
<one:Page xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote">
  <one:Outline><one:Position x="20" y="80" z="0"/><one:OEChildren>
    <one:OE><one:List><one:Number numberSequence="0" text="1."/></one:List><one:T><![CDATA[Head one]]></one:T></one:OE>
    <one:OE><one:T><![CDATA[Continuation one]]></one:T><one:OEChildren>
      <one:OE><one:T><![CDATA[<!--[if mathML]><math><semantics><mi>x</mi><annotation encoding="application/x-tex">x</annotation></semantics></math><![endif]-->]]></one:T></one:OE>
    </one:OEChildren></one:OE>
    <one:OE><one:List><one:Number numberSequence="0" text="2."/></one:List><one:T><![CDATA[Head two]]></one:T></one:OE>
    <one:OE><one:T><![CDATA[Continuation two]]></one:T></one:OE>
  </one:OEChildren></one:Outline>
</one:Page>`;
const localOrdered = convertNativeOneNoteXmlToMarkdown(localOrderedXml, { title: "Local order" });
assert.equal(localOrdered.stats.orderingSource, "localOneNoteXml");
assert.equal(localOrdered.stats.localOutlineElements, 5);
assert.equal(localOrdered.stats.localListItems, 2);
assert.equal(localOrdered.stats.repairedListOrphans, 0);
assert.equal(localOrdered.stats.recompiledListItems, 2);
assert.equal(localOrdered.stats.markdownMath, 1);
const localSequence = [
  localOrdered.markdown.indexOf("Head one"),
  localOrdered.markdown.indexOf("Continuation one"),
  localOrdered.markdown.indexOf("x"),
  localOrdered.markdown.indexOf("Head two"),
  localOrdered.markdown.indexOf("Continuation two")
];
assert.ok(localSequence.every((position) => position >= 0));
assert.deepEqual(localSequence, [...localSequence].sort((left, right) => left - right));

console.log("Markdown/OneNote round-trip tests passed");
