import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import path from "node:path";
import { createSuperDocClient } from "@superdoc/sdk";
import { SDK_STARTUP_TIMEOUT_MS } from "../sdk-runtime.js";
import { strFromU8, strToU8, zipSync } from "fflate";
import { unpack } from "../ooxml.js";
import { sampleDocx, ORIGINAL_TERM, PROPOSED_TERM } from "../server/sample.js";
import { assertToolSucceeded } from "../server/agent-loop.js";
import * as tasks from "./sdk.js";

const sha=(b:Uint8Array)=>createHash("sha256").update(b).digest("hex");
/** Deterministic synthetic example. It never reads a customer's file or calls a model. */
export async function runTaskWalkthrough(outputDirectory:string) {
  const out=path.resolve(outputDirectory);
  await mkdir(path.dirname(out),{recursive:true});
  // Refuse an existing directory, including an earlier successful run.
  await mkdir(out);
  const parts=unpack(sampleDocx());
  parts["word/document.xml"]=strToU8(strFromU8(parts["word/document.xml"]!).replace("<w:sectPr>",'<w:p><w:sdt><w:sdtPr><w:id w:val="12345"/><w:tag w:val="account-name"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Example Account</w:t></w:r></w:sdtContent></w:sdt></w:p><w:sectPr>'));
  const source=zipSync(parts),input=path.join(out,"synthetic-input.docx");
  await writeFile(input,source,{flag:"wx"});
  const client=createSuperDocClient({runtime:"v2",stateDir:path.join(out,"sdk-state"),startupTimeoutMs:SDK_STARTUP_TIMEOUT_MS,user:{name:"Synthetic reviewer",email:"review@example.test"}});
  const completed:string[]=[];
  const document=await client.open({doc:input}).catch(async error=>{await client.dispose();throw error;});
  try {
    const target=await tasks.findPassage(document,ORIGINAL_TERM);assert.equal(target.kind,"selection");completed.push("find-passage");
    await tasks.replaceTracked(document,ORIGINAL_TERM,PROPOSED_TERM);
    // One SDK revision can group both insertion and deletion markup. Verify
    // the saved DOCX below instead of assuming two revision identifiers.
    const pending=await document.trackChanges.list({limit:100});assert.ok(pending.total>0);
    const tracked=path.join(out,"tracked-proposal.docx");await tasks.saveForHandoff(document,tracked);
    const trackedXml=strFromU8(unpack(await readFile(tracked))["word/document.xml"]!);assert.match(trackedXml,/<w:ins\b/);assert.match(trackedXml,/<w:del\b/);completed.push("tracked-replacement");
    await tasks.insertNumberedClause(document,"Either party may request a review of the agreement.");completed.push("numbered-clause");
    const commentTarget=await tasks.findPassage(document,"Confidential information");
    assertToolSucceeded(await document.comments.create({target:commentTarget,text:"Synthetic reviewer asks about retention."}));
    const context=await tasks.readReviewContext(document);assert.equal(context.comments.length,1);assert.ok(context.revisions.length>0);completed.push("review-context");
    const table=await document.create.table({rows:2,columns:2});assert.ok(table.table);
    await tasks.changeTableCell(document,table.table.nodeId,1,1,"Quarterly review");completed.push("table-cell");
    await tasks.fillNamedControl(document,"account-name","Synthetic Partner");completed.push("named-control");
    const selected=pending.items[0]!;await tasks.decideRevision(document,selected.id,"accept");
    const remaining=await document.trackChanges.list({limit:100});assert.ok(!remaining.items.some(item=>item.id===selected.id));assert.ok(remaining.total>0);completed.push("decide-revision");
    const final=path.join(out,"saved-handoff.docx");await tasks.saveForHandoff(document,final);
    const saved=await readFile(final),xml=strFromU8(unpack(saved)["word/document.xml"]!);assert.match(xml,/numPr/);assert.match(xml,/Quarterly review/);assert.match(xml,/Synthetic Partner/);
    const reopened=await client.open({doc:final});
    try {const text=await reopened.getText({});assert.match(text,/Payment is due within 30 days/);assert.match(text,/Quarterly review/);assert.match(text,/Synthetic Partner/);assert.equal((await tasks.readReviewContext(reopened)).comments.length,1);}
    finally {await reopened.close({discard:true});}
    assert.equal(sha(await readFile(input)),sha(source));completed.push("save-handoff");
    const files=await Promise.all(["synthetic-input.docx","tracked-proposal.docx","saved-handoff.docx"].map(async name=>{const bytes=await readFile(path.join(out,name));return {name,bytes:bytes.length,sha256:sha(bytes)};}));
    const proof={schemaVersion:1,sdkVersion:"2.33.0",browserVersion:"2.36.0",synthetic:true,modelCalls:0,completedTasks:completed,allEightSdkTasksPassed:completed.length===8,sourceUnchanged:true,savedOutputReopened:true,remainingRevisionsPreserved:true,nativeWordExecution:false,browserWorkspaceExecution:false,taskPaneAccepted:false,files};
    await writeFile(path.join(out,"verification.json"),JSON.stringify(proof,null,2)+"\n",{flag:"wx"});
    return proof;
  } finally {try{await document.close({discard:true});}finally{await client.dispose();}}
}
