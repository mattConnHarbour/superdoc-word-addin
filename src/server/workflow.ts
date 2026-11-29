import { createHash, randomUUID } from "node:crypto";
import { Hono } from "hono";
import { bodyLimit } from "hono/body-limit";
import { z } from "zod";
import { strFromU8 } from "fflate";
import { ADDIN_ORIGIN, RUN_TIMEOUT_MS, type RunRequest, type RunResponse } from "../contract.js";
import { blocks, canonical, mainDocument, parseXml, unpack, W } from "../ooxml.js";
import { SAMPLE_POLICY, sampleDocx, runScriptedReview } from "./sample.js";

class WorkflowError extends Error {}

const MAX_BYTES = 3 * 1024 * 1024;
const base64 = z.string().min(4).max(4 * Math.ceil(MAX_BYTES / 3)).regex(/^[A-Za-z0-9+/]+={0,2}$/u);
const identity = z.object({ sessionId: z.uuid(), revision: z.number().int().positive() }).strict();
const capture = identity.extend({ documentBase64: base64 });
const proposalRequest = capture.extend({ mode: z.enum(["scripted", "model"]), prompt: z.string().trim().min(1).max(12_000) }).strict();
const proposalIdentity = identity.extend({ proposalId: z.uuid() }).strict();
const commitRequest = proposalIdentity.extend({ lease: z.uuid(), documentBase64: base64.optional() }).strict();
type Runner = (request: RunRequest, signal: AbortSignal) => Promise<RunResponse>;
type Proposal = { id: string; response: RunResponse; baseline: string; state: "review" | "applying" | "uncertain"; lease?: string };
type Session = { id: string; revision: number; documentBase64: string; updatedAt: number; proposal?: Proposal; busy: boolean; lastCommit?: { proposalId: string; lease: string; revision: number } };

function bytes(value: string): Buffer {
  const result = Buffer.from(value, "base64");
  if (result.length > MAX_BYTES || result.length < 4 || result.toString("base64") !== value || result.readUInt32LE(0) !== 0x04034b50) throw new WorkflowError("Invalid DOCX.");
  return result;
}
// A DOCX ZIP's serialization changes when Word saves it. Compare normalized body
// XML for the snapshot handoff, never a package-byte hash against a Word range.
export function bodyDigest(value: string): string {
  const document = mainDocument(unpack(bytes(value)));
  // Word renumbers revision IDs, rounds dates and removes the SDK's optional
  // revision extension attributes on Save As. These are not portable IDs.
  // Keep text, deletion/insertion placement, author, formatting and structure.
  // This handoff normalization never changes Word range preconditions.
  for (const name of ["ins", "del"]) for (const revision of Array.from(document.getElementsByTagNameNS(W, name))) {
    for (const attr of Array.from(revision.attributes)) {
      if ((attr.namespaceURI === W && ["id", "date"].includes(attr.localName ?? "")) || attr.namespaceURI === "urn:superdoc:tracked-change:1" || (attr.namespaceURI === "http://schemas.openxmlformats.org/markup-compatibility/2006" && attr.localName === "Ignorable")) revision.removeAttributeNode(attr);
    }
  }
  const body = blocks(document).map(canonical);
  return createHash("sha256").update(JSON.stringify(body)).digest("hex");
}
export function documentIdentity(value: string): string {
  // Word may rename customXml/superdoc-reference.xml to customXml/item1.xml.
  // Namespace and the nonsecret identity are the contract, not the ZIP path.
  const matches = Object.entries(unpack(bytes(value))).filter(([name]) => /^customXml\/[^/]+\.xml$/u.test(name)).flatMap(([, part]) => {
    const root = parseXml(strFromU8(part)).documentElement;
    return root?.namespaceURI === "urn:superdoc:local-reference:v1" ? [root.getAttribute("documentId")] : [];
  });
  if (matches.length !== 1 || !matches[0] || !z.uuid().safeParse(matches[0]).success) throw new WorkflowError("This DOCX has no unique shared document identity.");
  return matches[0];
}
function requireDocumentIdentity(value: string, id: string): void {
  if (documentIdentity(value) !== id) throw new WorkflowError("This DOCX does not belong to the shared document. Open the downloaded shared checkpoint first.");
}

export class WorkflowStore {
  private readonly sessions = new Map<string, Session>();
  constructor(private readonly now = Date.now) {}
  create(): Session {
    for (const [id, session] of this.sessions) if (this.now() - session.updatedAt > 60 * 60_000 && !session.busy && session.proposal?.state !== "applying" && session.proposal?.state !== "uncertain") this.sessions.delete(id);
    if (this.sessions.size >= 8) throw new WorkflowError("Session capacity reached. Restart this local demonstration after saving your work.");
    const id = randomUUID();
    const session: Session = { id, revision: 1, documentBase64: Buffer.from(sampleDocx(id)).toString("base64"), updatedAt: this.now(), busy: false };
    this.sessions.set(session.id, session);
    return session;
  }
  read(id: string): Session {
    const session = this.sessions.get(id);
    if (!session) throw new WorkflowError("Session not found. This local reference does not persist across server restarts.");
    return session;
  }
  current(id: string, revision: number): Session {
    const session = this.read(id);
    if (session.revision !== revision) throw new WorkflowError("Revision conflict. Save your local file before loading the latest shared checkpoint.");
    if (session.busy || session.proposal?.state === "applying" || session.proposal?.state === "uncertain") throw new WorkflowError("This session is applying an edit or needs manual recovery. Do not retry the edit.");
    return session;
  }
  checkpoint(id: string, revision: number, documentBase64: string): Session {
    const session = this.current(id, revision);
    requireDocumentIdentity(documentBase64, id);
    bodyDigest(documentBase64);
    session.documentBase64 = documentBase64;
    session.revision += 1;
    session.updatedAt = this.now();
    delete session.proposal;
    return session;
  }
  async propose(input: z.infer<typeof proposalRequest>, run: Runner, signal: AbortSignal): Promise<Session> {
    const session = this.current(input.sessionId, input.revision);
    requireDocumentIdentity(input.documentBase64, session.id);
    // The active surface is permitted to include its unsaved edits only against
    // the revision it actually loaded. A concurrent checkpoint invalidates it.
    const baseline = bodyDigest(input.documentBase64);
    session.busy = true;
    try {
      const request = { requestId: randomUUID(), documentBase64: input.documentBase64, prompt: input.prompt, history: [] };
      const response = await run(request, signal);
      signal.throwIfAborted();
      if (response.requestId !== request.requestId || response.sourceDigest !== createHash("sha256").update(bytes(input.documentBase64)).digest("hex")) throw new WorkflowError("Proposal identity did not match.");
      bodyDigest(response.documentBase64);
      requireDocumentIdentity(response.documentBase64, session.id);
      session.proposal = { id: randomUUID(), response, baseline, state: "review" };
      session.updatedAt = this.now();
      return session;
    } finally { session.busy = false; }
  }
  reserve(id: string, revision: number, proposalId: string, currentDocument: string): string {
    const session = this.current(id, revision);
    const proposal = session.proposal;
    if (!proposal || proposal.id !== proposalId || proposal.state !== "review") throw new WorkflowError("Proposal not available.");
    if (proposal.response.unsupportedReason) throw new WorkflowError("The Word fragment adapter cannot apply this proposal.");
    if (bodyDigest(currentDocument) !== proposal.baseline) throw new WorkflowError("The local document changed during review. Generate a new proposal.");
    proposal.state = "applying";
    proposal.lease = randomUUID();
    return proposal.lease;
  }
  finish(id: string, revision: number, proposalId: string, lease: string, appliedDocument?: string): Session {
    const session = this.read(id);
    if (session.lastCommit?.proposalId === proposalId && session.lastCommit.lease === lease) return session;
    const proposal = session.proposal;
    if (session.revision !== revision || proposal?.id !== proposalId || proposal.state !== "applying" || proposal.lease !== lease) throw new WorkflowError("Apply receipt does not match this session.");
    const output = appliedDocument ?? proposal.response.documentBase64;
    requireDocumentIdentity(output, id);
    if (bodyDigest(output) !== bodyDigest(proposal.response.documentBase64)) {
      proposal.state = "uncertain";
      throw new WorkflowError("The applied document differs from the proposal. Save both versions and inspect before continuing.");
    }
    session.documentBase64 = output;
    session.revision += 1;
    session.updatedAt = this.now();
    session.lastCommit = { proposalId, lease, revision: session.revision };
    delete session.proposal;
    return session;
  }
  stop(id: string, revision: number, proposalId: string, uncertain: boolean): Session {
    const session = this.read(id);
    if (session.revision !== revision || session.proposal?.id !== proposalId) throw new WorkflowError("Proposal no longer current.");
    if (session.busy) throw new WorkflowError("An operation is still running.");
    if (uncertain) session.proposal.state = "uncertain";
    else if (session.proposal.state === "review") delete session.proposal;
    else throw new WorkflowError("An apply already started. Save both versions and inspect; do not replay it.");
    return session;
  }
}

function view(session: Session) {
  return { sessionId: session.id, revision: session.revision, documentBase64: session.documentBase64, policy: SAMPLE_POLICY, proposal: session.proposal ? { id: session.proposal.id, state: session.proposal.state, response: session.proposal.response } : null, persistence: "Local memory only. Download your DOCX before restarting.", liveSync: false };
}

export type WorkflowFailureEvent = { event: "shared_workflow_failed"; requestId: string; action: string; code: string };

export function workflowRouter(model?: Runner, store = new WorkflowStore(), reportFailure: (event: WorkflowFailureEvent) => void = event => console.error(JSON.stringify(event))) {
  const app = new Hono();
  app.onError((error, c) => {
    if (error instanceof z.ZodError) return c.json({ error: "Invalid workflow request." }, 400);
    if (error instanceof WorkflowError) return c.json({ error: error.message }, 409);
    const requestId = randomUUID();
    const failure = error as Error & { code?: unknown; details?: { method?: unknown } };
    const allowedCodes = new Set(["HOST_TIMEOUT", "HOST_DISCONNECTED", "HOST_HANDSHAKE_FAILED", "HOST_PROTOCOL_ERROR", "CLI_BINARY_MISSING", "UNSUPPORTED_PLATFORM"]);
    const code = typeof failure.code === "string" && allowedCodes.has(failure.code) ? failure.code : "INTERNAL";
    const action = c.req.path.split("/").at(-1) ?? "unknown";
    const safeAction = ["create", "read", "checkpoint", "propose", "reserve", "finish", "stop"].includes(action) ? action : "unknown";
    // Errors can contain document text, prompts, paths or credentials. Report
    // only the generated correlation ID and bounded action/code categories.
    try { reportFailure({ event: "shared_workflow_failed", requestId, action: safeAction, code }); } catch { /* Logging must not change recovery behavior. */ }
    const proposal = safeAction === "propose";
    const message = proposal ? "The proposal did not complete. The shared document was not changed." : "The DOCX or operation could not be read. Save your local file before recovery.";
    const startup = proposal && code === "HOST_TIMEOUT" && failure.details?.method === "host.capabilities" ? " The backend document engine did not finish initializing." : "";
    return c.json({ error: message + startup + " Reference: " + requestId, requestId, errorCode: code }, 502);
  });
  app.use("*", bodyLimit({ maxSize: 4 * Math.ceil(MAX_BYTES / 3) + 100_000, onError: (c) => c.json({ error: "This reference accepts DOCX files up to 3 MB." }, 413) }));
  app.use("*", async (c, next) => {
    if (c.req.header("origin") !== ADDIN_ORIGIN || !c.req.header("content-type")?.startsWith("application/json")) return c.json({ error: "Use the local reference UI." }, 403);
    await next();
  });
  app.post("/create", async (c) => { z.object({}).strict().parse(await c.req.json()); return c.json(view(store.create())); });
  app.post("/read", async (c) => { const input = identity.parse(await c.req.json()); return c.json(view(store.read(input.sessionId))); });
  app.post("/checkpoint", async (c) => { const input = capture.strict().parse(await c.req.json()); return c.json(view(store.checkpoint(input.sessionId, input.revision, input.documentBase64))); });
  app.post("/propose", async (c) => {
    const input = proposalRequest.parse(await c.req.json());
    const runner = input.mode === "scripted" ? runScriptedReview : model;
    if (!runner) return c.json({ error: "Optional model mode requires the server's OPENAI_API_KEY. Scripted mode needs no key." }, 503);
    return c.json(view(await store.propose(input, runner, AbortSignal.any([c.req.raw.signal, AbortSignal.timeout(RUN_TIMEOUT_MS)]))));
  });
  app.post("/reserve", async (c) => { const input = proposalIdentity.extend({ documentBase64: base64 }).parse(await c.req.json()); return c.json({ lease: store.reserve(input.sessionId, input.revision, input.proposalId, input.documentBase64) }); });
  app.post("/finish", async (c) => { const input = commitRequest.parse(await c.req.json()); return c.json(view(store.finish(input.sessionId, input.revision, input.proposalId, input.lease, input.documentBase64))); });
  app.post("/stop", async (c) => { const input = proposalIdentity.extend({ uncertain: z.boolean() }).parse(await c.req.json()); return c.json(view(store.stop(input.sessionId, input.revision, input.proposalId, input.uncertain))); });
  return app;
}
