import { strToU8, zipSync } from "fflate";
import { runDocumentOperation } from "./agent.js";
import { assertToolSucceeded } from "./agent-loop.js";
import type { RunRequest } from "../contract.js";

// Application policy stays on the server, outside the DOCX. This is synthetic
// evaluation data, not a customer's policy or a product default.
export const SAMPLE_POLICY = Object.freeze({
  id: "synthetic-account-policy-v1", account: "Example Account", maxPaymentDays: 30,
  instruction: "Propose payment within 30 days. A person must approve the proposal and separately decide tracked revisions.",
});
export const ORIGINAL_TERM = "Payment is due within 60 days of invoice.";
export const PROPOSED_TERM = "Payment is due within 30 days of invoice.";

export function sampleDocx(documentId?: string): Uint8Array {
  const w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const parts: Record<string, Uint8Array> = {
    "[Content_Types].xml": strToU8('<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'),
    "_rels/.rels": strToU8('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'),
    "word/document.xml": strToU8(`<?xml version="1.0"?><w:document xmlns:w="${w}"><w:body><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Synthetic services agreement</w:t></w:r></w:p><w:p><w:r><w:t>${ORIGINAL_TERM}</w:t></w:r></w:p><w:p><w:r><w:t>Confidential information remains protected for two years.</w:t></w:r></w:p><w:p><w:r><w:t>Both parties must approve any material change.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`),
  };
  if (documentId) {
    parts["customXml/superdoc-reference.xml"] = strToU8(`<reference xmlns="urn:superdoc:local-reference:v1" documentId="${documentId}"/>`);
    parts["word/_rels/document.xml.rels"] = strToU8('<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdReference" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/superdoc-reference.xml"/></Relationships>');
  }
  return zipSync(parts);
}

export function runScriptedReview(request: RunRequest, signal: AbortSignal) {
  return runDocumentOperation(request, signal, async (document) => {
    const found = await document.query.match({ select: { type: "text", pattern: ORIGINAL_TERM }, require: "all" });
    const item = found.items[0];
    if (found.items.length !== 1 || !item || item.matchKind !== "text") throw new Error("The demonstration requires one unchanged synthetic payment clause. No proposal was created.");
    const receipt = await document.replace({ target: item.target, text: PROPOSED_TERM, changeMode: "tracked" });
    assertToolSucceeded(receipt);
    const revisions = await document.trackChanges.list({ limit: 100, offset: 0 });
    if (!revisions.total) throw new Error("The expected tracked revision was not created.");
    return { message: `Scripted proposal: change payment from 60 to ${SAMPLE_POLICY.maxPaymentDays} days under ${SAMPLE_POLICY.id}. No model was called. Approving this proposal inserts tracked changes; it does not accept them.`, toolsUsed: ["doc.query.match", "doc.replace", "doc.trackChanges.list"] };
  });
}
