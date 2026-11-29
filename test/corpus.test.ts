import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { test } from "node:test";
import { blocks, blockKind, mainDocument, serialize, unpack } from "../src/ooxml.js";
import { assertSupportedMarkup } from "../src/server/changes/blocks.js";
import { unzipSync, strFromU8 } from "fflate";

const root = "test/fixtures/migration-corpus";
const manifest = JSON.parse(await readFile(path.join(root, "cases.json"), "utf8"));

test("migration corpus has 40 hash-bound synthetic inputs with separate schema and execution evidence", async () => {
  assert.equal(manifest.cases.length, 40);
  assert.deepEqual(Object.fromEntries(["focused", "combined", "unsupported", "malformed"].map(group => [group, manifest.cases.filter((c: any) => c.group === group).length])), { focused: 8, combined: 16, unsupported: 8, malformed: 8 });
  for (const item of manifest.cases) {
    const data = await readFile(path.join(root, item.file));
    assert.equal(data.length, item.bytes, item.id);
    assert.equal(createHash("sha256").update(data).digest("hex"), item.sha256, item.id);
    if (item.group !== "malformed") assert.equal(item.openXmlValidation.valid, true, item.id);
    else assert.equal(item.openXmlValidation, null);
  }
  assert.equal(manifest.nativeWordQualified, false);
});

test("the 24-file Word roundtrip proof binds saved outputs, original cases and sanitized native receipts", async () => {
  const proof = JSON.parse(await readFile(path.join(root, "word-roundtrip-proof.json"), "utf8"));
  const archive = await readFile(path.join(root, proof.archive.file));
  const digest = (data: Uint8Array) => createHash("sha256").update(data).digest("hex");
  assert.equal(archive.length, proof.archive.bytes);
  assert.equal(digest(archive), proof.archive.sha256);
  const entries = unzipSync(archive);
  const expected = manifest.cases.filter((c: any) => c.expect === "sdk-roundtrip").map((c: any) => c.id).sort();
  assert.deepEqual(proof.cases.map((c: any) => c.id).sort(), expected);
  assert.equal(Object.keys(entries).length, expected.length * 2);
  for (const item of proof.cases) {
    assert.equal(digest(entries[item.wordOutputFile]!), item.wordOutputSha256, item.id);
    assert.equal(digest(entries[item.receiptFile]!), item.receiptSha256, item.id);
    const receipt = JSON.parse(strFromU8(entries[item.receiptFile]!));
    assert.equal(receipt.inputSha256, item.sdkOutputSha256);
    assert.equal(receipt.roundtripSha256, item.wordOutputSha256);
    assert.equal(receipt.jobId, item.jobId);
    assert.equal(receipt.status, "verified");
    assert.equal(receipt.open, "ok");
    assert.equal(receipt.save, "ok");
    assert.equal(receipt.fingerprint.wordVersion, proof.wordVersion);
    assert.equal(Object.hasOwn(receipt, "input"), false);
    assert.equal(Object.hasOwn(receipt, "roundtrip"), false);
  }
});

for (const item of manifest.cases.filter((c: any) => c.group === "malformed" || c.group === "unsupported")) {
  test(`corpus preflight refuses ${item.id}`, async () => {
    const input = await readFile(path.join(root, item.file));
    const before = createHash("sha256").update(input).digest("hex");
    const preflight = () => {
      const document = mainDocument(unpack(input));
      for (const block of blocks(document)) {
        blockKind(block);
        assertSupportedMarkup(serialize(block));
      }
    };
    if (item.group === "malformed") assert.throws(preflight, new RegExp(item.error), item.id);
    else assert.throws(preflight, /cannot safely reconcile|top-level block/, item.id);
    assert.equal(createHash("sha256").update(await readFile(path.join(root, item.file))).digest("hex"), before);
  });
}
