import assert from "node:assert/strict";
import childProcess, { type ChildProcess } from "node:child_process";
import { syncBuiltinESMExports } from "node:module";
import { PassThrough } from "node:stream";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { createHash, randomUUID } from "node:crypto";
import { test } from "node:test";
import { createSuperDocClient } from "@superdoc/sdk";
import { runScriptedReview, sampleDocx, PROPOSED_TERM } from "../src/server/sample.js";
import { runTaskWalkthrough } from "../src/recipes/walkthrough.js";

// Delay only the first real SDK host's stdout. No response is fabricated or
// edited: the same CLI receives the original request and produces every byte.
async function afterColdHandshake<T>(operation: () => Promise<T>): Promise<T> {
  const original = childProcess.spawn;
  const cleanups: Array<() => void> = [];
  let delayed = false, heldBytes = 0, released = false;
  childProcess.spawn = ((...args: any[]) => {
    const child = (original as (...args: any[]) => ChildProcess)(...args);
    if (delayed || !Array.isArray(args[1]) || !args[1].includes("host") || !args[1].includes("--stdio")) return child;
    delayed = true;
    const stdout = child.stdout;
    assert.ok(stdout, "The actual SDK host must expose its stdout");
    const gate = new PassThrough(), buffers: Buffer[] = [];
    let ended = false;
    const timer = setTimeout(() => {
      released = true;
      for (const buffer of buffers) gate.write(buffer);
      buffers.length = 0;
      if (ended) gate.end();
    }, 6_000);
    stdout.on("data", (chunk: Buffer) => {
      if (released) gate.write(chunk);
      else { const bytes = Buffer.from(chunk); heldBytes += bytes.length; buffers.push(bytes); }
    });
    stdout.on("end", () => { ended = true; if (released) gate.end(); });
    child.once("close", () => { clearTimeout(timer); if (!released) gate.end(); });
    cleanups.push(() => { clearTimeout(timer); gate.destroy(); });
    return new Proxy(child, { get(target, key) {
      if (key === "stdout") return gate;
      const value = Reflect.get(target, key, target);
      return typeof value === "function" ? value.bind(target) : value;
    } });
  }) as typeof childProcess.spawn;
  syncBuiltinESMExports();
  try {
    const result = await operation();
    assert.equal(delayed, true);
    assert.equal(released, true);
    assert.ok(heldBytes > 0, "The delayed response must come from the real host");
    return result;
  } finally {
    childProcess.spawn = original;
    syncBuiltinESMExports();
    for (const cleanup of cleanups) cleanup();
  }
}

test("the backend permits cold SDK initialization before a real tracked edit and reopen", { timeout: 90_000 }, async () => {
  const root = await mkdtemp(path.join(tmpdir(), "sdk-cold-backend-"));
  try {
    const input = Buffer.from(sampleDocx(randomUUID())), requestId = randomUUID();
    const response = await afterColdHandshake(() => runScriptedReview({
      requestId, documentBase64: input.toString("base64"), prompt: "Apply the synthetic payment policy.", history: [],
    }, AbortSignal.timeout(60_000)));
    assert.equal(response.requestId, requestId);
    assert.equal(response.sourceDigest, createHash("sha256").update(input).digest("hex"));
    assert.ok(response.patches && response.patches.length > 0);
    const output = path.join(root, "proposal.docx");
    await writeFile(output, Buffer.from(response.documentBase64, "base64"));
    const client = createSuperDocClient({ runtime: "v2", startupTimeoutMs: 30_000, stateDir: path.join(root, "verify") });
    try {
      const document = await client.open({ doc: output });
      try { assert.ok((await document.getText({})).includes(PROPOSED_TERM)); assert.ok((await document.trackChanges.list({ limit: 100 })).total > 0); }
      finally { await document.close({ discard: true }); }
    } finally { await client.dispose(); }
  } finally { await rm(root, { recursive: true, force: true }); }
});

test("the runnable walkthrough permits cold SDK initialization and still verifies all eight saved tasks", { timeout: 90_000 }, async () => {
  const root = await mkdtemp(path.join(tmpdir(), "sdk-cold-walkthrough-"));
  try {
    const result = await afterColdHandshake(() => runTaskWalkthrough(path.join(root, "output")));
    assert.equal(result.allEightSdkTasksPassed, true);
    assert.equal(result.sourceUnchanged, true);
    assert.equal(result.savedOutputReopened, true);
    assert.equal(result.modelCalls, 0);
    assert.equal(result.nativeWordExecution, false);
    assert.equal(JSON.parse(await readFile(path.join(root, "output/verification.json"), "utf8")).completedTasks.length, 8);
  } finally { await rm(root, { recursive: true, force: true }); }
});
