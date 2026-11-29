import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { mkdtemp, readFile, rm } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { strFromU8 } from "fflate";
import { createSuperDocClient } from "@superdoc/sdk";
import { unpack } from "../src/ooxml.js";
import { replaceTracked, saveForHandoff } from "../src/recipes/sdk.js";
import { ORIGINAL_TERM, PROPOSED_TERM } from "../src/server/sample.js";

const root = "test/fixtures/migration-corpus";
const manifest = JSON.parse(await readFile(path.join(root, "cases.json"), "utf8"));

// Real SDK regression. It does not establish native Word or fragment-bridge proof.
test("24 focused/combined corpus documents preserve source and unrelated content through a tracked SDK edit/save/reopen", { timeout: 180_000 }, async () => {
  const out = await mkdtemp(path.join(tmpdir(), "migration-corpus-"));
  const client = createSuperDocClient({ runtime: "v2", stateDir: path.join(out, "state"), user: { name: "Migration reviewer", email: "synthetic@example.test" } });
  try {
    for (const item of manifest.cases.filter((c: any) => c.expect === "sdk-roundtrip")) {
      const source = path.resolve(root, item.file);
      const before = createHash("sha256").update(await readFile(source)).digest("hex");
      const doc = await client.open({ doc: source });
      const originalText = await doc.getText({});
      const originalComments = await doc.comments.list({ limit: 100 });
      const originalRevisions = await doc.trackChanges.list({ limit: 100 });
      assert.equal(originalComments.total, originalComments.items.length, item.id);
      assert.equal(originalRevisions.total, originalRevisions.items.length, item.id);
      const output = path.join(out, item.file);
      try {
        await replaceTracked(doc, ORIGINAL_TERM, PROPOSED_TERM);
        await saveForHandoff(doc, output);
      } finally { await doc.close({ discard: true }); }
      const parts = unpack(await readFile(output));
      const xml = strFromU8(parts["word/document.xml"]!);
      assert.match(xml, /<w:ins\b/, item.id);
      assert.match(xml, /<w:del\b/, item.id);
      assert.ok(xml.includes(`UNCHANGED-${item.id}`), item.id);
      if (item.features.includes("numbering")) assert.match(xml, /numPr/, item.id);
      if (item.features.includes("tables")) assert.match(xml, /<w:tbl\b/, item.id);
      if (item.features.includes("controls")) assert.match(xml, /account-name/, item.id);
      if (item.features.includes("revisions")) assert.match(xml, /Other reviewer/, item.id);
      if (item.features.includes("comments")) assert.ok(parts["word/comments.xml"], item.id);
      const reopened = await client.open({ doc: output });
      try {
        const text = await reopened.getText({});
        assert.equal(text, originalText.replace(ORIGINAL_TERM, PROPOSED_TERM), `${item.id}: full visible body text`);
        const comments = await reopened.comments.list({ limit: 100 });
        const commentMeaning = (items: typeof comments.items) => items.map(({ text, creatorName, createdTime, anchoredText, replyCount, status }) => ({ text, creatorName, createdTime, anchoredText, replyCount, status }));
        assert.equal(comments.total, originalComments.total, `${item.id}: comment count`);
        assert.deepEqual(commentMeaning(comments.items), commentMeaning(originalComments.items), `${item.id}: comment bodies, anchors and metadata`);
        const revisions = await reopened.trackChanges.list({ limit: 100 });
        const priorRevisions = (items: typeof revisions.items) => items.filter(x => x.author === "Other reviewer").map(({ author, date, type, insertedText, deletedText }) => ({ author, date, type, insertedText, deletedText }));
        assert.deepEqual(priorRevisions(revisions.items), priorRevisions(originalRevisions.items), `${item.id}: unrelated revision content and author`);
        assert.ok(text.includes(PROPOSED_TERM), item.id);
        assert.ok(text.includes(`UNCHANGED-${item.id}`), item.id);
        if (item.features.includes("comments")) assert.equal((await reopened.comments.list({ limit: 100 })).total, 1, item.id);
      } finally { await reopened.close({ discard: true }); }
      assert.equal(createHash("sha256").update(await readFile(source)).digest("hex"), before, item.id);
    }
  } finally { try { await client.dispose(); } finally { await rm(out, { recursive: true, force: true }); } }
});
