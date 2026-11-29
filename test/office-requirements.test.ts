import assert from "node:assert/strict";
import { test } from "node:test";
import { readTaskMap } from "../scripts/task-map.js";
import * as recipes from "../src/recipes/office.js";

test("each Office recipe refuses an unavailable API set before touching the document", async () => {
  const original = Object.getOwnPropertyDescriptor(globalThis, "Office");
  try {
    const data = await readTaskMap();
    for (const task of data.manifest.tasks) {
      const requested: string[] = [];
      Object.defineProperty(globalThis, "Office", { configurable: true, value: { context: { requirements: {
        isSetSupported: (set: string, version: string) => { assert.equal(set, "WordApi"); requested.push(version); return false; },
      } } } });
      let accessed = false;
      const context = new Proxy({}, { get() { accessed = true; throw new Error("Document accessed before admission"); } });
      const recipe = recipes[task.function as keyof typeof recipes] as (...args: unknown[]) => Promise<unknown>;
      await assert.rejects(recipe(context), /requires WordApi/);
      assert.equal(accessed, false);
      const declared = task.officeRequirement.match(/WordApi (\d+\.\d+)/)?.[1];
      assert.deepEqual(requested, [declared], task.id);
    }
  } finally {
    if (original) Object.defineProperty(globalThis, "Office", original);
    else Reflect.deleteProperty(globalThis, "Office");
  }
});
