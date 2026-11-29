# Move document logic out of an Office.js add-in

Keep your existing Word add-in. Use SuperDoc for supported DOCX inspection,
editing and review operations behind your application API. Keep Office.js for
the open Word host: task-pane lifecycle, document capture, tracked host ranges,
supported fragment application, ribbon commands and host-specific UI.

Start with the add-in your users already use, then reuse backend document
operations and agent tools when you add an in-app editor. Each surface keeps
its own integration and review controls.
This reference is not an Office.js runtime compatibility layer. It does not
replace `Word.run`, `load`, `sync`, authentication or the host manifest by
changing an import.

## Choose the deployment and data boundary

Run the SDK and Document API in your backend. Your application owns DOCX storage,
retention, permissions and model calls. Word still manages its active document.
The local reference keeps temporary checkpoints in memory, while a production
application supplies durable storage. Review the [data boundary](SHARED-WORKFLOW.md#where-the-document-work-runs-and-where-data-lives)
before adding a model provider or private documents.

## Run the first tracked edit in Word

Start with the [Word-first quickstart](../README.md#run-a-tracked-edit-in-word):
create the synthetic agreement in the pane, open its downloaded DOCX in Word,
prepare the scripted 60-to-30-day proposal, approve its tracked replacement,
inspect revisions and save. Then load a saved checkpoint in the browser editor.
No model key is needed. Keep proposal approval separate from accepting revisions.

## Inspect SDK tasks before porting a private document

From a clone of this repository:

```sh
pnpm install --frozen-lockfile
pnpm demo:tasks --out .tmp/first-docx-result
```

Inspect `synthetic-input.docx`, `tracked-proposal.docx`, `saved-handoff.docx`
and `verification.json` in the new directory. The walkthrough calls the real
SDK without a model, Word installation, certificate or private upload. It
preserves the input and refuses to overwrite an existing output directory.
SDK results alone do not verify an add-in in Word.

For the actual Word task pane, follow [installation](../AGENTS.md#install-and-run-the-add-in).
Use the scripted proposal before connecting your own model. The local backend
keeps sessions in memory and is an evaluation service, not production hosting.

## Port one document workflow

1. Choose a user action in the existing add-in, such as reading review context
   or proposing one tracked replacement. Preserve its input and expected result
   as a synthetic fixture before changing its implementation.
2. Use the [task and member map](OFFICEJS-TASK-MAP.md) to identify the supported
   SuperDoc operation, semantic differences, required Word API set and bridge
   boundary. A mapped SDK operation does not establish fragment support.
3. Keep application identity, authorization, model calls, policy, persistence
   and approval UX in your application. The model proposes wording; SuperDoc
   performs the supported document operation and returns its result.
4. Extract the [adapter modules](../AGENTS.md#extract-the-adapters-into-a-users-application)
   into the existing application. Keep the source hash, target freshness,
   request identity, range cleanup and uncertain-write handling together.
5. Run the operation against the SDK, save/reopen its output and inspect the
   relevant DOCX parts. Then test the supported Word handoff in real Word.
6. Decide whether to port another action, retain native Office.js for it, or
   hold it as unsupported. Preserve unresolved dependencies in the migration
   report. Do not silently remove an existing feature to complete the port.

## Give this task to your coding agent

```text
Help me move supported document operations from this Word add-in to SuperDoc.
Do not change code yet. Read this guide, OFFICEJS-TASK-MAP.md, the complete
recipe files and PRODUCTION-ADOPTION.md from the same source revision.
Use the maintained SuperDoc Node SDK and Document API docs for API details.

Inspect the actual project, including aliases, dynamic calls, manifest,
requirement checks, task-pane/ribbon code, authentication, persistence,
events, model tools and proposal/revision approval behavior.

Report each relevant dependency with file/line evidence and classify it:
mechanical mapping (only with equivalent verified behavior), redesign,
retain in Office.js, or unsupported/unresolved. Explain what remains in the
Word host and why. Do not infer completeness from a text search or omit
dynamic usage you could not resolve.

Propose the smallest one-workflow port and synthetic input/output test first.
Preserve identity, authorization, model provider, business rules, tenant and
document boundaries, review requirements, current UI and persistence.
Do not add an embedded editor unless this project's goal requires it.
Do not replace Office.js wholesale, invent a drop-in shim, disable tracking,
accept revisions automatically or use full-document replacement as recovery.

After the migration change is approved, make a small patch, run the relevant
checks, inspect saved DOCX output and exercise the actual add-in host.
Produce a migration report listing changed behavior, retained Office.js,
unsupported/unresolved dependencies, versions, tests, failures and recovery.
Do not claim customer production readiness from this local example alone.
```

## Keep the production boundaries

Proposal approval applies tracked edits. Accepting a revision is a separate
application-authorized action. Word proxies and SDK targets are not portable
cross-surface IDs. Re-resolve after changes, and inspect uncertain writes
instead of replaying them.

The shared adapter currently handles a narrower body-fragment subset than the
SDK. Read [the bridge limits](../README.md#scope-and-limits) before porting
comments, controls, numbering or document-wide changes. Keep the native Word
implementation for features outside that qualified subset.

Use the [production adoption checklist](PRODUCTION-ADOPTION.md) before a pilot.
For optional Word/browser checkpoints, read [the shared workflow](SHARED-WORKFLOW.md).
Use the [Node SDK guide](https://docs.superdoc.dev/agents/automation/node-sdk/)
and [Word requirement sets](https://learn.microsoft.com/en-us/office/dev/add-ins/reference/requirement-sets/word-api-requirement-sets)
as maintained API references. This guide and its runnable reference belong in
the main documentation's migration journey; the example is executable proof,
not a separate source of broader compatibility claims.
