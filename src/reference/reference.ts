import { runResponseSchema, errorMessage, type RunResponse } from "../contract.js";
import { captureFragmentSource, applyFragmentUpdate, releaseFragmentSource, type Snapshot } from "../taskpane/operations.js";
import { readCompressedDocument, bytesToBase64 } from "../taskpane/office/files.js";
import { officeReady } from "../taskpane/office/host.js";

type Shared = { sessionId: string; revision: number; documentBase64: string; policy: { instruction: string }; proposal: null | { id: string; state: string; response: RunResponse } };
const word = new URLSearchParams(location.search).get("surface") === "word";
document.body.classList.toggle("word", word);
function node<T extends HTMLElement>(id: string) { const item = document.getElementById(id); if (!item) throw new Error(`Missing ${id}`); return item as T; }
const status = node("status");
const code = node<HTMLInputElement>("code");
const mode = node<HTMLSelectElement>("mode");
let shared: Shared | undefined;
let source: Snapshot | undefined;
let busy = false;
let surfaceReady = false;
let web: typeof import("./web-editor.js") | undefined;

async function api<T>(action: string, body: unknown): Promise<T> {
  const response = await fetch(`/api/workflow/${action}`, { method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(body), signal: AbortSignal.timeout(125_000) });
  const value = await response.json();
  if (!response.ok) throw new Error(typeof value.error === "string" ? value.error : "The operation did not complete.");
  return value as T;
}
function identity() { if (!shared) throw new Error("Start or load a checkpoint."); return { sessionId: shared.sessionId, revision: shared.revision }; }
function proposalIdentity() { if (!shared?.proposal) throw new Error("Prepare a proposal first."); return { ...identity(), proposalId: shared.proposal.id }; }
function render() {
  for (const id of ["checkpoint", "propose"]) node<HTMLButtonElement>(id).disabled = !shared || !surfaceReady || busy || Boolean(shared.proposal);
  node<HTMLButtonElement>("download").disabled = !shared || busy;
  node<HTMLButtonElement>("download-proposal").disabled = !shared?.proposal || busy;
  if (!shared) return;
  code.value = `${shared.sessionId}:${shared.revision}`;
  node("identity").textContent = `Document ${shared.sessionId} · checkpoint ${shared.revision}`;
  node("policy").textContent = `Application policy: ${shared.policy.instruction}`;
  node("proposal").hidden = !shared.proposal;
  if (shared.proposal) {
    node("summary").textContent = `${shared.proposal.response.message}${shared.proposal.response.unsupportedReason ? ` Adapter hold: ${shared.proposal.response.unsupportedReason}` : ""}`;
    node<HTMLButtonElement>("approve").disabled = busy || shared.proposal.state !== "review" || Boolean(shared.proposal.response.unsupportedReason);
    node<HTMLButtonElement>("decline").disabled = busy || shared.proposal.state !== "review";
  }
}
async function capture() { return word ? bytesToBase64(await readCompressedDocument(Office.context.document)) : (await web!.capture()); }
async function operation(work: () => Promise<void>) {
  if (busy) return;
  busy = true; render();
  for (const id of ["create", "connect"]) node(id).querySelectorAll<HTMLButtonElement>("button").forEach((b) => { b.disabled = true; });
  node<HTMLButtonElement>("create").disabled = true;
  try { await work(); } catch (error) { status.textContent = errorMessage(error); }
  finally { busy = false; node<HTMLButtonElement>("create").disabled = false; node("connect").querySelectorAll<HTMLButtonElement>("button").forEach((b) => { b.disabled = false; }); render(); }
}
async function show(value: Shared) {
  surfaceReady = false;
  shared = value;
  await releaseFragmentSource().catch(() => {});
  source = undefined;
  if (!word) { await web!.openEditor(value.documentBase64); web!.setReadOnly(Boolean(value.proposal)); }
  surfaceReady = true;
  render();
}
node("create").addEventListener("click", () => void operation(async () => {
  if (shared && !confirm("Save your current file first. Start a new local synthetic document?")) return;
  await show(await api<Shared>("create", {}));
  status.textContent = word ? "Download this checkpoint and open that file in Word before preparing a proposal." : "Synthetic agreement ready. No model has been called.";
}));
node("connect").addEventListener("submit", (event) => { event.preventDefault(); void operation(async () => {
  if (shared && !confirm("Loading replaces the browser view. Download any local edits first. Continue?")) return;
  const [sessionId, revisionText] = code.value.trim().split(":");
  const revision = Number(revisionText);
  const value = await api<Shared>("read", { sessionId, revision });
  if (value.revision !== revision) throw new Error(`That checkpoint is stale. The latest is ${value.sessionId}:${value.revision}. Save local edits before loading it.`);
  await show(value);
  status.textContent = word ? "Shared context loaded. Open this checkpoint’s DOCX in Word. Saving or proposing uses this revision guard." : "Shared checkpoint loaded. This is a manual handoff, not live sync.";
}); });
node("checkpoint").addEventListener("click", () => void operation(async () => {
  const value = await api<Shared>("checkpoint", { ...identity(), documentBase64: await capture() });
  shared = value; status.textContent = "Shared checkpoint saved. Copy the updated code to continue on the other surface.";
}));
node("download").addEventListener("click", () => void operation(async () => {
  if (!shared) return;
  const value = word ? shared.documentBase64 : await web!.capture();
  const bytes = Uint8Array.from(atob(value), (c) => c.charCodeAt(0));
  const url = URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
  const link = document.createElement("a"); link.href = url; link.download = `shared-${shared.sessionId}-r${shared.revision}.docx`; link.click(); setTimeout(() => URL.revokeObjectURL(url), 1000);
  status.textContent = "Downloaded the active surface’s DOCX. Downloading does not publish a shared checkpoint.";
}));
node("download-proposal").addEventListener("click", () => {
  if (!shared?.proposal) return;
  const bytes = Uint8Array.from(atob(shared.proposal.response.documentBase64), (c) => c.charCodeAt(0));
  const url = URL.createObjectURL(new Blob([bytes], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }));
  const link = document.createElement("a"); link.href = url; link.download = `proposal-${shared.proposal.id}.docx`; link.click(); setTimeout(() => URL.revokeObjectURL(url), 1000);
});
node("propose").addEventListener("click", () => void operation(async () => {
  if (word) source = await captureFragmentSource();
  else web!.setReadOnly(true);
  status.textContent = "Preparing a proposal. The active document will not be changed until approval.";
  try {
    const documentBase64 = source?.base64 ?? await capture();
    shared = await api<Shared>("propose", { ...identity(), documentBase64, mode: mode.value, prompt: node<HTMLTextAreaElement>("prompt").value });
    if (shared.proposal) shared.proposal.response = runResponseSchema.parse(shared.proposal.response);
    status.textContent = "Review the proposal below. Tracked revision acceptance is a separate human action.";
  } catch (error) { await releaseFragmentSource().catch(() => {}); source = undefined; web?.setReadOnly(false); throw error; }
}));
node("decline").addEventListener("click", () => void operation(async () => {
  shared = await api<Shared>("stop", { ...proposalIdentity(), uncertain: false });
  await releaseFragmentSource().catch(() => {}); source = undefined; web?.setReadOnly(false);
  status.textContent = "Proposal declined. Neither the shared checkpoint nor the active document was changed.";
}));
node("approve").addEventListener("click", () => void operation(async () => {
  const input = proposalIdentity();
  const proposal = shared!.proposal!;
  if (word && !source) throw new Error("This pane did not capture the proposal’s Word ranges. Decline and regenerate the proposal here.");
  const { lease } = await api<{ lease: string }>("reserve", { ...input, documentBase64: await capture() });
  let writeStarted = false;
  try {
    let appliedDocument: string | undefined;
    if (word) {
      const applied = await applyFragmentUpdate({ source: source!, patches: proposal.response.patches, signal: new AbortController().signal, beforeWrite: () => { writeStarted = true; status.textContent = "Applying approved tracked fragments in Word…"; } });
      if (!applied) throw new Error("An affected Word range changed. No fragment was applied. This session is held; save your current file before recovery.");
      appliedDocument = await capture();
    }
    shared = await api<Shared>("finish", { ...input, lease, ...(appliedDocument ? { documentBase64: appliedDocument } : {}) });
    if (!word) { surfaceReady = false; await web!.openEditor(shared.documentBase64); web!.setReadOnly(false); surfaceReady = true; }
    status.textContent = "Tracked proposal applied and shared checkpoint saved. Revisions remain pending until a person accepts or rejects them.";
  } catch (error) {
    surfaceReady = false;
    await api("stop", { ...input, uncertain: true }).catch(() => {});
    if (shared?.proposal) shared.proposal.state = "uncertain";
    throw new Error(`${writeStarted ? "Word may contain partial edits. " : ""}${errorMessage(error)} Save local work and inspect both versions. Do not retry this proposal.`);
  } finally { await releaseFragmentSource().catch(() => {}); source = undefined; }
}));

void (async () => {
  try {
    if (word) {
      node("surface").textContent = "Word workspace";
      await new Promise<void>((resolve, reject) => { const script = document.createElement("script"); script.src = "https://appsforoffice.microsoft.com/lib/1/hosted/office.js"; script.onload = () => resolve(); script.onerror = () => reject(new Error("Office.js did not load.")); document.head.append(script); });
      if (!await officeReady()) throw new Error("Open this reference in desktop Word with WordApi 1.5 and compressed file access.");
    } else { web = await import("./web-editor.js"); }
    const health = await (await fetch("/api/health")).json();
    mode.options[1]!.disabled = !health.modelReady;
    status.textContent = "Ready. Start a synthetic agreement or load an existing checkpoint. No model key is required for the scripted example.";
  } catch (error) { status.textContent = errorMessage(error); node<HTMLButtonElement>("create").disabled = true; }
})();
