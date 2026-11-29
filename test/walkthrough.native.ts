import assert from "node:assert/strict";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { runTaskWalkthrough } from "../src/recipes/walkthrough.js";

test("no-key walkthrough emits eight real SDK results and refuses to overwrite its source/output",{timeout:90_000},async()=>{
  const root=await mkdtemp(path.join(tmpdir(),"task-walkthrough-")),out=path.join(root,"outputs");
  try {
    const result=await runTaskWalkthrough(out);
    assert.equal(result.completedTasks.length,8);assert.equal(new Set(result.completedTasks).size,8);
    assert.equal(result.allEightSdkTasksPassed,true);assert.equal(result.savedOutputReopened,true);assert.equal(result.sourceUnchanged,true);
    assert.equal(result.nativeWordExecution,false);assert.equal(result.modelCalls,0);
    const before=await readFile(path.join(out,"verification.json"));
    await assert.rejects(runTaskWalkthrough(out),{code:"EEXIST"});
    assert.deepEqual(await readFile(path.join(out,"verification.json")),before);
  } finally {await rm(root,{recursive:true,force:true});}
});
