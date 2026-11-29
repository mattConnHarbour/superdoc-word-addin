# Use one DOCX workflow in Word and your application

Use Office.js where work belongs inside Word. Use the SuperDoc browser editor
inside your application and the Node.js SDK for document work without an open
Word window. This reference shares application policy and a versioned DOCX
checkpoint between those surfaces. It does not emulate Office.js or provide
production real-time coauthoring.

## Start in Word without a model key

Follow [Run a tracked edit in Word](../README.md#run-a-tracked-edit-in-word).
Install with Node 22+ and pinned pnpm 11.28.12, trust the local development
certificate with `pnpm certs`, and run `pnpm dev` on the Word PC. Sideload the
manifest through the normal Windows catalog process. Keep loopback HTTPS port
3000 and the existing Origin/Host guards.

Start the synthetic agreement **inside the Word pane**, copy its checkpoint code,
download the DOCX and open it in Word. Reopen the pane in that file and load the
code before preparing the scripted proposal. Its payment clause starts at
60 days. The server's synthetic policy proposes 30 days through deterministic
SDK operations. No LLM or provider key is needed. Preparation and decline leave
Word unchanged; approval applies tracked edits, not revision acceptance.
Inspect the pending changes and save the DOCX in Word.

## Continue in your application's editor

Choose **Save shared checkpoint** in the Word pane and copy the new code.
Open <https://localhost:3000/reference.html> in the browser and load that code.
The editor loads the saved state. Your backend operations, policy and agent
tools can serve both surfaces; the Word connector and browser integration are
separate. There is no automatic cross-surface polling or live coauthoring.
A separate Word review action can accept or reject revisions before saving a
new checkpoint. Do not confuse proposal approval with that review decision.

## Add your own model deliberately

Set `OPENAI_API_KEY` only in the backend environment and restart. Choose optional
model mode deliberately. The reference selects `gpt-5.4`, disables response
storage and automatic SDK retries, and supplies the same `full` preset and
tracked-edit policy to tools, prompt and dispatch. Your model chooses proposed
edits. SuperDoc provides document context, operations and results. A correct
operation does not establish that the model chose the right wording.

The fragment bridge requires desktop Word with WordApi 1.5 and
CompressedFile 1.1. Some task-map recipes need higher requirement sets, including
WordApi 1.6 for revision management. Word on the web does not provide the same
compressed DOCX export used by this adapter. Check the actual host before using
an Office API. The recipes do not turn every SDK operation into a supported
Word fragment.

## What is shared

- A stable nonsecret document identity in a custom XML part. It contains no
  model key, policy, customer context or authentication token.
- An application-owned revision number and immutable synthetic policy object
  on the local server.
- A proposal bound to the source capture and revision. SDK targets are resolved
  from that document, not constructed from Word paragraph indices.
- A separate apply reservation and completion receipt. Duplicate completion
  does not apply the proposal again.

Source hashes bind a DOCX response to its request. Word range preconditions use
Word's own OOXML baseline, not a ZIP-byte comparison against that range. The
shared completion additionally checks normalized body structure. The recorded
Word Save As control renamed the custom XML part, renumbered revision IDs,
rounded revision timestamps and removed optional SDK revision extensions.
Identity lookup follows the part's namespace. Handoff comparison allows those
metadata rewrites while retaining text, revision placement, author, formatting
and structure. Word range preconditions are unchanged. Unexpected
serialization differences hold for inspection; they are not silently accepted.

## Where the document work runs and where data lives

Self-host the SuperDoc SDK in your application backend. Its Document API finds
passages, prepares tracked edits, inspects results and saves DOCX output there.
The browser editor runs in your application’s client. Office.js connects the
Word pane to the active file; Word manages that file and its configured storage.
Your application controls backend DOCX storage, retention, access and review.

This local reference keeps temporary DOCX checkpoints and policy in the backend’s
memory. Restarting loses those sessions. A production application needs its own
durable storage and authorization; a checkpoint code is not an access token.
SuperDoc document processing in this deployment does not require uploading the
DOCX to a SuperDoc-hosted processing service.

Your application also chooses the model and what document context to send it.
An external model provider is a separate data destination. Optional model mode
in this reference sends document content and the prompt to its configured
provider. The scripted quickstart makes no model calls. Self-hosting the SDK
does not automatically keep content local if your application calls an external
model or storage service.

## Limits and recovery

This is a single-operator local reference: eight in-memory sessions, 3 MB per
DOCX, and an hour-long cleanup window for inactive sessions. Restarting loses
session state. Download files before restarting. A session code is an identifier,
not production authentication. There is no telemetry in the local example.
SDK temporary files are removed after each operation. Optional model mode sends
the DOCX content and prompt to the configured model provider.

Stale checkpoint saves refuse. If a range changed during proposal review,
regenerate from the current file. Do not retry after a partial or unknown Word
write. Save the current Word file, download the proposed DOCX and shared
checkpoint, and compare them before starting a new session. The held session
is not automatically reopened. Preserve the original file as recovery input.

The body adapter handles supported paragraphs and tables. Native revision IDs
must resolve to body blocks. Unresolved revision ownership, comments, bookmarks,
protected fragments, headers, footers, sections, styles and unsupported package
changes refuse. A table is a complete table-fragment unit. No automatic
whole-document replacement fallback runs in Word.

Failed tool receipts and incomplete batches abort the proposal session rather
than letting a model summarize partial work as success. Direct-only operations,
including revision acceptance, remain outside the tracked-only agent policy.
Use a separately authorized application action for human review decisions.

## Verification

The [dated native Word evaluation](NATIVE-WORD-QUALIFICATION.md) passed the
shared proposal, separate revision decision, checkpoint save and eight native
Office.js recipes, with five independently reopened outputs. Its source and
host limits are separate from the SDK/browser checks below.

`pnpm typecheck`, `pnpm test`, `pnpm test:native`, `pnpm build`, then
`pnpm exec playwright install chromium webkit` and `pnpm test:browser`.

The native-named SDK suite executes the embedded document runtime, not Microsoft
Word UI. It checks the eight task recipes, saved-output reopen, fragment journal,
tracked-only policy and shared-proposal guards. Browser checks use production
bundles, real SDK operations, tracked DOCX downloads, Chromium desktop/phone and
WebKit phone profiles. They do not establish physical-phone behavior, native
Word compatibility, production authentication, live sync or a performance claim.

Record real Word version, setup, input/output hashes, screenshots and saved
files separately when qualifying Word. Do not promote SDK tests or browser
emulation into a Word claim. The live showcase is a later, separately measured
body-text experiment, not a property of this checkpoint reference.
