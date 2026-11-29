# Qualify an add-in migration for production

The reference is local evaluation code. Its in-memory session code is not user
authentication, durable persistence or tenant isolation. An install base is not
a concurrency benchmark. Qualify the actual customer application before rollout.

## Migration coverage

Keep a report beside the application change with source revisions, package
versions, Word builds, supported hosts, synthetic input hashes and outputs.
List each workflow's old behavior, new behavior, retained Office.js, different
semantics and unresolved dependencies. Do not call the migration complete by
deleting the old feature. An SDK operation, native Word operation and bridge
handoff each need their own proof.

The shared adapter requires desktop WordApi 1.5 and CompressedFile 1.1. The
review-context and revision-decision recipes require WordApi 1.6. Each recipe
checks its own API set before accessing the document. The compressed-file
adapter is not supported by this reference on Word on the web. Do not claim
native Mac, browser-Word or mobile-Word support from browser emulation.

## Required application controls

- Reuse the application's authenticated API and authorize every document,
  tenant, model tool, proposal approval and revision decision.
- Replace memory-only persistence with the application's durable document and
  workflow store. Keep expected-revision checks, idempotency, expiry, bounded
  concurrency, cleanup and recovery through restart and failover.
- Keep model credentials server-side. Validate inputs and resource limits,
  prevent unsafe file/network parameters and bound document processing.
- Keep document content, prompts, filenames and private identities out of
  analytics and error logs. Retain useful sanitized operation/error receipts.
- Define permitted API origins, TLS, dependency updates, secret management,
  artifact licensing and incident ownership for the actual deployment.

Unexpected shared-workflow failures return a server-generated `requestId` and
bounded `errorCode`, correlated with the backend's `shared_workflow_failed`
event. Use that reference and the tested versions for diagnosis. The default
event contains no raw exception, document, prompt, file path or credential.
An engine-initialization hint is separate from an edit result. A reference does
not authorize retrying a write whose outcome is unknown.

The backend and runnable walkthrough allow up to 30 seconds for a cold SDK
engine to initialize. This startup budget is separate from the backend's
unchanged 30-second document-operation timeout. The cold-start regression holds
the real host's output for six seconds, then checks actual SDK edits and saved
outputs. It does not qualify a slower edit, retry an uncertain write or replace
native Word testing. Preserve these separate budgets when extracting the code.

## Verification matrix

The [native Word evaluation](NATIVE-WORD-QUALIFICATION.md) records the supported
shared-workflow test, eight independent Office.js recipes and five Word reopen
checks. It does not qualify all eight tasks through the fragment bridge or
replace this customer-application matrix.

Run the [eight task recipes](OFFICEJS-TASK-MAP.md) and the application's
synthetic representative workflows. For mutations, verify the operation
receipt, saved DOCX parts, reopen result, intended change and unrelated content.
For visual claims, inspect real Word rendering. Use supported hosts and builds,
not type checking or browser emulation as a substitute.

The [saved Word corpus proof](../test/fixtures/migration-corpus/word-roundtrip-proof.json)
records 24 synthetic SDK outputs opened and saved by Microsoft Word
16.0.17928.20392 on November 29, 2026, then reopened in the SDK. Visible body text,
comment bodies/anchors/metadata, other reviewers' revisions and both sides of
the proposed tracked replacement survived. Checks also retain table rows/cells
and their text, named-control tags/titles/values, and native numbering semantics.
Each file receives one payment-clause replacement; these other structures are
preserved rather than edited in this corpus pass. Its linked ZIP includes the saved
files and native receipts without local paths. This automated Save As suppresses
alerts. It does not qualify interactive repair dialogs, every DOCX feature,
the live task pane, all bridge operations or customer production scale.

Exercise missing/ambiguous targets, duplicate tags, expired sessions, source
changes during review, concurrent writers, duplicate and delayed responses,
disconnect/reconnect, process restart, failed persistence and uncertain native
writes. No automatic replay or whole-document replacement may mask a failure.
Check proposal decline and authorization refusal without source mutation.

Test the application's comments, revision attribution, tables, numbering,
fields, styles, resources and supported languages with approved synthetic
fixtures. Keep unsupported features visible. Office batches are not a promise
of atomicity; record observed undo behavior without generalizing it.

Compare cold/warm performance, memory, operation and save latency with the old
implementation under the same conditions. Separate model time and document
time. Load-test the real authenticated backend at its expected concurrency,
including overload and cleanup. Do not load-test a production service without
its operator's authorization.

## Progressive rollout and recovery

1. Qualify the reference and migration contract with reproducible outputs.
2. Test the actual add-in internally, then with an opt-in customer cohort.
3. Keep the prior integration behind an application-controlled switch while
   expanding gradually, using the customer's real success/error thresholds.
4. Rehearse disabling new operations without overwriting newer documents.
   Preserve compatible readers and checkpoint data when reverting code.
5. Monitor sanitized failures, conflicts, recovery events, latency and successful
   verified outputs. Pause expansion on data loss, authorization failure or a
   correctness defect in a supported workflow.

Public docs and an evaluation may ship with explicit limits. Broad host support,
Marketplace readiness and customer production acceptance require their own
evidence and approvals. Run `pnpm typecheck`, `pnpm test`, `pnpm test:native`,
`pnpm build`, `pnpm test:browser` and `pnpm validate` for this reference; the
native-named suite executes the SuperDoc SDK, not Microsoft Word.
