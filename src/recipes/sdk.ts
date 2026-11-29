import type { SuperDocDocument } from "@superdoc/sdk";
import { assertToolSucceeded } from "../server/agent-loop.js";

/** Resolve from the current revision. Never cache this target across edits. */
export async function findPassage(document: SuperDocDocument, text: string) {
  const result = await document.query.match({ select: { type: "text", pattern: text, mode: "contains", caseSensitive: true, wholeWord: false }, require: "all" });
  const item = result.items[0];
  if (result.items.length !== 1 || !item || item.matchKind !== "text") throw new Error("Expected one passage. Resolve missing or ambiguous text before editing.");
  return item.target;
}
export async function replaceTracked(document: SuperDocDocument, text: string, replacement: string): Promise<Awaited<ReturnType<SuperDocDocument["replace"]>>> {
  const target = await findPassage(document, text);
  const result = await document.replace({ target, text: replacement, changeMode: "tracked" });
  assertToolSucceeded(result); return result;
}
/** Creates real list structure, not a literal '1.' prefix. Check conversion diagnostics. */
export async function insertNumberedClause(document: SuperDocDocument, clause: string): Promise<Awaited<ReturnType<SuperDocDocument["insert"]>>> {
  const result = await document.insert({ type: "markdown", value: `1. ${clause}`, changeMode: "tracked" });
  assertToolSucceeded(result); return result;
}
export async function readReviewContext(document: SuperDocDocument) {
  const comments = [], revisions = [];
  for (let offset = 0; ; offset += 100) {
    const page = await document.comments.list({ offset, limit: 100 });
    if (page.total > 1000) throw new Error("Comment context exceeds this example's budget.");
    comments.push(...page.items);
    if (comments.length >= page.total) break;
    if (!page.items.length || comments.length > 1000) throw new Error("Comment context is incomplete or exceeds this example's budget.");
  }
  for (let offset = 0; ; offset += 100) {
    const page = await document.trackChanges.list({ offset, limit: 100 });
    if (page.total > 1000) throw new Error("Revision context exceeds this example's budget.");
    revisions.push(...page.items);
    if (revisions.length >= page.total) break;
    if (!page.items.length || revisions.length > 1000) throw new Error("Revision context is incomplete or exceeds this example's budget.");
  }
  return { comments, revisions };
}
export async function changeTableCell(document: SuperDocDocument, tableId: string, row: number, column: number, text: string): Promise<Awaited<ReturnType<SuperDocDocument["tables"]["setCellText"]>>> {
  const result = await document.tables.setCellText({ nodeId: tableId, rowIndex: row, columnIndex: column, text });
  assertToolSucceeded(result); return result;
}
export async function fillNamedControl(document: SuperDocDocument, tag: string, value: string): Promise<Awaited<ReturnType<SuperDocDocument["contentControls"]["text"]["setValue"]>>> {
  const controls = await document.contentControls.list({ tag, limit: 2 });
  const control = controls.items[0];
  if (controls.total !== 1 || !control) throw new Error("Expected one content control with that tag.");
  const result = await document.contentControls.text.setValue({ target: control.target, value });
  assertToolSucceeded(result); return result;
}
/** Application-owned human review action. Do not expose through the tracked-only agent. */
export async function decideRevision(document: SuperDocDocument, revisionId: string, decision: "accept" | "reject"): Promise<Awaited<ReturnType<SuperDocDocument["trackChanges"]["decide"]>>> {
  const result = await document.trackChanges.decide({ target: { kind: "id", id: revisionId }, decision });
  assertToolSucceeded(result); return result;
}
export async function saveForHandoff(document: SuperDocDocument, applicationOutputPath: string): Promise<Awaited<ReturnType<SuperDocDocument["save"]>>> {
  return document.save({ out: applicationOutputPath });
}
