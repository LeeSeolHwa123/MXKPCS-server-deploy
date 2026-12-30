import assert from "node:assert/strict";
import fs from "node:fs/promises";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { createRequire } from "node:module";
import { transformWithOxc } from "vite";
import React from "react";
import { renderToStaticMarkup } from "react-dom/server";

const require=createRequire(import.meta.url);
const root=path.resolve(path.dirname(fileURLToPath(import.meta.url)),"..");
const sourcePath=path.join(root,"app.jsx");
let source=await fs.readFile(sourcePath,"utf8");
source=source.replace('from "react"',`from "${pathToFileURL(require.resolve("react")).href}"`)
  .replace('from "xlsx"',`from "${pathToFileURL(require.resolve("xlsx")).href}"`)
  .replace('from "./lib/xrf-identity.js"',`from "${pathToFileURL(path.join(root,"lib","xrf-identity.js")).href}"`);
source+="\nexport { SampleLabelTab, VISUAL_UAT_ALL_ITEMS, applyPeriodBasedCategories, deriveReplacementRelations, applyCurrentRiskPolicy, isComplianceTarget, isOperationalManagedItem, itemStatusPeriods, nextDueOfItem, sampleLabelRowsOfMonth, sampleLabelItemsFromText, sampleLabelListRows, buildSampleLabelSheetHtml, normalizeSampleLabelOffset };\n";
const transformed=await transformWithOxc(source,sourcePath,{lang:"jsx",jsx:{runtime:"automatic"}});
const executable=transformed.code.replace('from "react/jsx-runtime"',`from "${pathToFileURL(require.resolve("react/jsx-runtime")).href}"`);
const app=await import(`data:text/javascript;base64,${Buffer.from(executable).toString("base64")}`);

const items=app.applyPeriodBasedCategories(app.deriveReplacementRelations(app.VISUAL_UAT_ALL_ITEMS).map(app.applyCurrentRiskPolicy));
const item=items.find(candidate=>app.isOperationalManagedItem(candidate) && app.isComplianceTarget(candidate)
  && app.itemStatusPeriods(candidate).some(period=>!period.measured && period.due
    && period.due.slice(0,7)!==app.nextDueOfItem(candidate)?.slice(0,7)));
assert.ok(item,"fixture with multiple open due months is required");
const period=app.itemStatusPeriods(item).find(candidate=>!candidate.measured && candidate.due
  && candidate.due.slice(0,7)!==app.nextDueOfItem(item)?.slice(0,7));
const month=period.due.slice(0,7);
const expected=app.sampleLabelRowsOfMonth([item],month)[0].due;
const props={items:[item],filtered:[item],selected:[item],dueMonthsFilter:[month],buckets:[],lang:"en",inp:{}};
const rowFor=initialSource=>renderToStaticMarkup(React.createElement(app.SampleLabelTab,{...props,initialSource}))
  .match(/<tr[^>]*data-label-row="[^"]+"[\s\S]*?<\/tr>/)?.[0]||"";
assert.ok(rowFor("filter").includes(expected),"filtered labels must use the selected due month");
assert.ok(rowFor("selected").includes(expected),"selected labels must preserve the selected due month");
assert.equal(app.sampleLabelListRows([item],[item,item],[month,month]).length,1,"duplicate selections and months must not duplicate labels");
assert.equal(app.sampleLabelListRows([item],[item],["1900-01"]).length,0,"items without a matching open due month must be excluded");
assert.equal(app.sampleLabelListRows([],[item],[month]).length,0,"non-operational items must not be added through the list");
assert.equal(app.sampleLabelListRows([item],[item],[])[0].due,app.nextDueOfItem(item));
for(const [value,expectedOffset] of [["bad",0],[100,5],[-100,-5],[1.3,1.5]]){
  assert.equal(app.normalizeSampleLabelOffset(value),expectedOffset);
}
const codes=["P-06","C-25","C-18-01","C-18-02"].map(code=>({code}));
const read=text=>app.sampleLabelItemsFromText(text,codes).map(item=>item.code);
assert.deepEqual(read("P06 P18 P-06 P-06 C–25"),["P-06","C-25"]);
assert.deepEqual(read("C-18-01 C-18-02"),["C-18-01","C-18-02"]);
assert.deepEqual(read("P18 2027-01-19"),[]);
assert.equal(app.sampleLabelItemsFromText("B-OO",[{code:"B-00"},{code:"8-00"}]).length,0);
const labelRow=app.sampleLabelRowsOfMonth([item],month)[0];
for(const [count,pages] of [[0,0],[1,1],[64,1],[65,1],[66,2],[130,2],[131,3]]){
  const rows=Array.from({length:count},()=>labelRow);
  const html=app.buildSampleLabelSheetHtml(rows,"en","Test",{grid:true});
  assert.equal((html.match(/<section class="page">/g)||[]).length,pages);
  assert.equal((html.match(/<div class="label">/g)||[]).length,pages*65);
}
const escaped=app.buildSampleLabelSheetHtml([{...labelRow,code:'<img src=x onerror="1">',item:{...item,nameEn:'<script>alert(1)</script>'}}],"en");
assert.ok(!escaped.includes("<script>"));
assert.ok(!escaped.includes("<img"));
console.log("sample-label filtering, selection, print pagination and escaping: PASS");