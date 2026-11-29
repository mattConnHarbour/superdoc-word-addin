import assert from "node:assert/strict";
import { test } from "node:test";
import { readFile } from "node:fs/promises";
import type { SuperDocDocument } from "@superdoc/sdk";
import { readReviewContext, findPassage, fillNamedControl } from "../src/recipes/sdk.js";
import { escapeHtml, htmlTaskMap, jsonTaskMap, markdownTaskMap, readTaskMap, taskMapSchema } from "../scripts/task-map.js";

test("mapping outputs preserve the same eight tasks, source snippets and native-host limits",async()=>{
  const data=await readTaskMap(),md=markdownTaskMap(data),html=htmlTaskMap(data),json=jsonTaskMap(data);
  assert.equal(await readFile("docs/OFFICEJS-TASK-MAP.md","utf8"),md,"Regenerate the task map after a source change");
  assert.equal(json.tasks.length,8);assert.equal(json.compatibilityLayer,false);
  for(const task of json.tasks){assert.ok(md.includes(`id="${task.id}"`));assert.ok(html.includes(`id="${task.id}"`));assert.ok(md.includes(task.officeSource));assert.ok(md.includes(task.sdkSource));assert.ok(html.includes(escapeHtml(task.goal)));assert.ok(task.recovery&&task.difference&&task.preconditions&&task.success);}
  assert.match(md,/eight Office.js recipe passes and one scripted shared workflow/);
  assert.match(html,/No document, editor, model or analytics starts/);
  assert.ok(html.includes('href="/native-word-proof.json"'));
  const native=JSON.parse(await readFile("docs/native-word-proof.json","utf8"));
  assert.deepEqual(native.nativeOfficeRecipes,data.manifest.tasks.map(task=>task.id));
  assert.equal(native.independentWordReopen.count,5);
  assert.equal(native.independentWordReopen.cases.length,5);
  assert.equal(native.limits.allEightFragmentBridgeOperationsQualified,false);
  assert.equal(native.limits.customerScaleOrMarketplaceQualification,false);
  assert.equal(native.limits.nativeMacOrWordWebQualified,false);
});
test("map validation refuses missing recovery, untrusted docs URLs and fake compatibility claims",async()=>{
  const {manifest}=await readTaskMap();
  for(const change of [(v:any)=>delete v.tasks[0].recovery,(v:any)=>v.tasks[0].officeDocs="javascript:alert(1)",(v:any)=>v.compatibilityLayer=true]){const bad=structuredClone(manifest);change(bad);assert.throws(()=>taskMapSchema.parse(bad));}
});
test("map source and text are escaped rather than interpreted as HTML",async()=>{
  const data=await readTaskMap();data.manifest.tasks[0]!.goal='<script>alert("not executable")</script>';data.sources.office.set("findPassage",'<img src=x onerror="alert(1)">');
  const html=htmlTaskMap(data);assert.ok(!html.includes('<img src=x'));assert.ok(!html.includes('<script>alert('));assert.ok(html.includes('&lt;img'));assert.ok(html.includes('&lt;script&gt;'));
});
test("ambiguous passage and duplicate control selectors refuse before mutation",async()=>{
  let writes=0;
  const document={query:{match:async()=>({items:[{matchKind:"text",target:{}},{matchKind:"text",target:{}}]})},replace:async()=>{writes++;},contentControls:{list:async()=>({total:2,items:[{target:{}}]}),text:{setValue:async()=>{writes++;}}}} as unknown as SuperDocDocument;
  await assert.rejects(findPassage(document,"ambiguous"),/Expected one/);await assert.rejects(fillNamedControl(document,"duplicate","refuse"),/Expected one/);assert.equal(writes,0);
});
test("review context refuses truncated pages and an oversized collection",async()=>{
  for(const page of [{total:2,items:[]},{total:1001,items:[]}]){
    const document={comments:{list:async()=>page}} as unknown as SuperDocDocument;
    await assert.rejects(readReviewContext(document),/incomplete|budget/);
  }
  let offsetSeen:number[]=[];
  const document={comments:{list:async({offset}:{offset:number})=>{offsetSeen.push(offset);return {total:101,items:offset===0?Array(100).fill({id:"synthetic"}):[{id:"last"}]};}},trackChanges:{list:async()=>({total:0,items:[]})}} as unknown as SuperDocDocument;
  assert.equal((await readReviewContext(document)).comments.length,101);assert.deepEqual(offsetSeen,[0,100]);
});
