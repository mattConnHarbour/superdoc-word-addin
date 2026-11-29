import assert from "node:assert/strict";
import { test } from "node:test";
import { strFromU8 } from "fflate";
import { WorkflowStore } from "../src/server/workflow.js";
import { runScriptedReview } from "../src/server/sample.js";
import { mainDocument, unpack, W } from "../src/ooxml.js";
import { createSuperDocClient, dispatchSuperDocTool } from "@superdoc/sdk";
import { TOOL_OPTIONS } from "../src/server/agent-loop.js";

test("the no-key shared proposal creates tracked revisions, preserves identity and commits only after approval", { timeout: 90_000 }, async () => {
  const store = new WorkflowStore(), session = store.create(), original = session.documentBase64;
  await store.propose({ sessionId: session.id, revision: 1, documentBase64: original, mode: "scripted", prompt: "Review" }, runScriptedReview, new AbortController().signal);
  assert.equal(session.revision, 1); assert.equal(session.documentBase64, original);
  const proposal = session.proposal!;
  assert.equal(proposal.response.unsupportedReason, undefined);
  assert.equal(proposal.response.patches.length, 1);
  const parts = unpack(Buffer.from(proposal.response.documentBase64, "base64"));
  const xml = strFromU8(parts["word/document.xml"]!);
  assert.match(xml, /<w:ins\b/); assert.match(xml, /<w:del\b/);
  const currentText = Array.from(mainDocument(parts).getElementsByTagNameNS(W, "t"), (node) => node.textContent ?? "").join("");
  assert.match(currentText, /Payment is due within 30 days of invoice\./); assert.match(currentText, /two years/);
  const lease = store.reserve(session.id, 1, proposal.id, original);
  store.finish(session.id, 1, proposal.id, lease);
  assert.equal(session.revision, 2);
  assert.equal(session.documentBase64, proposal.response.documentBase64);
});

test("tracked-only full tools refuse a raw revision acceptance call", { timeout: 30_000 }, async () => {
  const client = createSuperDocClient({ runtime: "v2" });
  try {
    const document = await client.open({});
    await assert.rejects(dispatchSuperDocTool(document, "superdoc_api_call", { operationId: "doc.trackChanges.decide", args: { decision: "accept", target: { kind: "all" } } }, TOOL_OPTIONS), /refus|tracked|direct/i);
  } finally { await client.dispose(); }
});
