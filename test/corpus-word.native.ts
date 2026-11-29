import assert from "node:assert/strict";
import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { test } from "node:test";
import { createSuperDocClient } from "@superdoc/sdk";
import { strFromU8, unzipSync } from "fflate";
import { DOMParser } from "@xmldom/xmldom";
import { ORIGINAL_TERM, PROPOSED_TERM } from "../src/server/sample.js";

function structures(data: Uint8Array) {
  const parts = unzipSync(data);
  const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const parse = (name: string) => new DOMParser().parseFromString(strFromU8(parts[name]!), "application/xml");
  const document = parse("word/document.xml");
  const numbering = parts["word/numbering.xml"] ? parse("word/numbering.xml") : undefined;
  const all = (node: any, name: string): any[] => Array.from(node?.getElementsByTagNameNS(ns, name) ?? []);
  const children = (node: any, name: string): any[] => Array.from(node?.childNodes ?? []).filter((x: any) => x.nodeType === 1 && x.namespaceURI === ns && x.localName === name);
  const child = (node: any, name: string) => children(node, name)[0];
  const value = (node: any, name = "val") => node?.getAttributeNS(ns, name) ?? null;
  const text = (node: any) => all(node, "t").map(x => x.textContent).join("");
  const tables = all(document, "tbl").map(table => children(table, "tr").map(row => children(row, "tc").map(text)));
  const controls = all(document, "sdt").map(control => {
    const properties = child(control, "sdtPr");
    return { tag: value(child(properties, "tag")), title: value(child(properties, "alias")), text: text(child(control, "sdtContent")) };
  });
  const lists = all(document, "p").flatMap(paragraph => {
    const properties = child(child(paragraph, "pPr"), "numPr");
    if (!properties) return [];
    const id = value(child(properties, "numId"));
    const level = Number(value(child(properties, "ilvl")) ?? 0);
    const instance = all(numbering, "num").find(x => value(x, "numId") === id);
    const abstractId = value(child(instance, "abstractNumId"));
    const definition = all(numbering, "abstractNum").find(x => value(x, "abstractNumId") === abstractId);
    const definitionLevel = children(definition, "lvl").find(x => Number(value(x, "ilvl")) === level);
    const override = children(instance, "lvlOverride").find(x => Number(value(x, "ilvl")) === level);
    return [{ text: text(paragraph), level, format: value(child(definitionLevel, "numFmt")), pattern: value(child(definitionLevel, "lvlText")), start: Number(value(child(override, "startOverride")) ?? value(child(definitionLevel, "start")) ?? 1) }];
  });
  return { tables, controls, lists };
}

test("the SDK reopens 24 real Word-saved corpus outputs with the intended edit and unrelated review content", { timeout: 180_000 }, async () => {
  const root = "test/fixtures/migration-corpus";
  const proof = JSON.parse(await readFile(path.join(root, "word-roundtrip-proof.json"), "utf8"));
  const corpus = JSON.parse(await readFile(path.join(root, "cases.json"), "utf8"));
  const archive = unzipSync(await readFile(path.join(root, proof.archive.file)));
  const out = await mkdtemp(path.join(tmpdir(), "migration-word-corpus-"));
  const client = createSuperDocClient({ runtime: "v2", stateDir: path.join(out, "state") });
  const commentsMeaning = (items: any[]) => items.map(({ text, creatorName, createdTime, anchoredText, replyCount, status }) => ({ text, creatorName, createdTime, anchoredText, replyCount, status }));
  const otherRevisions = (items: any[]) => items.filter(x => x.author === "Other reviewer").map(({ author, date, type, insertedText, deletedText }) => ({ author, date, type, insertedText, deletedText }));
  try {
    for (const item of proof.cases) {
      const original = corpus.cases.find((c: any) => c.id === item.id);
      assert.equal(original.expect, "sdk-roundtrip");
      assert.deepEqual(structures(archive[item.wordOutputFile]!), structures(await readFile(path.join(root, original.file))), item.id + ": tables, named controls and numbering semantics");
      const source = await client.open({ doc: path.resolve(root, original.file) });
      let text, comments, revisions;
      try {
        text = await source.getText({});
        comments = await source.comments.list({ limit: 100 });
        revisions = await source.trackChanges.list({ limit: 100 });
      } finally { await source.close({ discard: true }); }
      assert.equal(path.basename(item.wordOutputFile), item.wordOutputFile);
      const file = path.join(out, item.wordOutputFile);
      await writeFile(file, archive[item.wordOutputFile]!, { flag: "wx" });
      const saved = await client.open({ doc: file });
      try {
        assert.equal(await saved.getText({}), text.replace(ORIGINAL_TERM, PROPOSED_TERM), item.id);
        const afterComments = await saved.comments.list({ limit: 100 });
        assert.equal(afterComments.total, comments.total, item.id);
        assert.deepEqual(commentsMeaning(afterComments.items), commentsMeaning(comments.items), item.id);
        const afterRevisions = await saved.trackChanges.list({ limit: 100 });
        assert.deepEqual(otherRevisions(afterRevisions.items), otherRevisions(revisions.items), item.id);
        assert.ok(afterRevisions.total >= 1, item.id);
        const document = new DOMParser().parseFromString(strFromU8(unzipSync(archive[item.wordOutputFile]!)["word/document.xml"]!), "application/xml");
        const ns = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const ours = (kind: string) => Array.from(document.getElementsByTagNameNS(ns, kind)).filter(x => x.getAttributeNS(ns, "author") === "Migration reviewer");
        assert.ok(ours("ins").some(x => x.textContent === "30"), item.id);
        assert.ok(ours("del").some(x => x.textContent === "60"), item.id);
      } finally { await saved.close({ discard: true }); }
    }
  } finally { try { await client.dispose(); } finally { await rm(out, { recursive: true, force: true }); } }
});
