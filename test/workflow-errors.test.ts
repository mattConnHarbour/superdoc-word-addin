import assert from "node:assert/strict";
import { test } from "node:test";
import { Hono } from "hono";
import { workflowRouter, WorkflowStore } from "../src/server/workflow.js";
import { ADDIN_ORIGIN } from "../src/contract.js";

const privateValue = "PRIVATE_DOC_TEXT_AND_MODEL_KEY_SENTINEL";
const uuid = /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/u;

async function failProposal(report: (event: any) => void, code = "HOST_TIMEOUT") {
  const store = new WorkflowStore(), session = store.create(), original = session.documentBase64;
  const failure = Object.assign(new Error(privateValue), { code, details: { method: "host.capabilities", privateValue } });
  const app = new Hono().route("/api/workflow", workflowRouter(async () => { throw failure; }, store, report));
  const response = await app.fetch(new Request(ADDIN_ORIGIN + "/api/workflow/propose", {
    method: "POST", headers: { origin: ADDIN_ORIGIN, "Content-Type": "application/json" },
    body: JSON.stringify({ sessionId: session.id, revision: 1, documentBase64: original, mode: "model", prompt: privateValue }),
  }));
  const value = await response.json() as { error: string; requestId: string; errorCode: string };
  assert.equal(response.status, 502);
  assert.match(value.requestId, uuid);
  assert.ok(value.error.includes(value.requestId));
  assert.ok(!JSON.stringify(value).includes(privateValue));
  assert.equal(session.documentBase64, original);
  assert.equal(session.revision, 1);
  assert.equal(session.proposal, undefined);
  assert.equal(session.busy, false);
  return value;
}

test("a failed proposal has a correlated privacy-bounded backend diagnostic and leaves the document unchanged", async () => {
  const events: any[] = [];
  const value = await failProposal(event => events.push(event));
  assert.equal(value.errorCode, "HOST_TIMEOUT");
  assert.match(value.error, /initializ|start/u);
  assert.equal(events.length, 1);
  assert.deepEqual(events[0], { event: "shared_workflow_failed", requestId: value.requestId, action: "propose", code: "HOST_TIMEOUT" });
  assert.ok(!JSON.stringify(events).includes(privateValue));
});

test("a failing logger and an untrusted error code cannot leak data or change the recovery response", async () => {
  const value = await failProposal(() => { throw new Error(privateValue); }, privateValue);
  assert.equal(value.errorCode, "INTERNAL");
  assert.match(value.error, /proposal did not complete/u);
});
