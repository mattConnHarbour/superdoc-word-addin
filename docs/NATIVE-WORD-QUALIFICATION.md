# Native Word evaluation results

On November 29, 2026, the scripted shared workflow and all eight paired Office.js
recipes passed in real desktop Word on Windows with WordApi 1.6. The tested
runtime source is `a93268ef75c84f23e503dbce2c86264670ac237b`, using SDK 2.33.0.
The [sanitized result and file hashes](native-word-proof.json) bind the result
to that source. Later documentation changes do not rerun Word.

## Shared workflow

The task pane loaded checkpoint 1 and read the original 60-day payment clause.
Preparing a proposal left Word unchanged. Explicit test approval applied a
tracked deletion of 60 and insertion of 30, then advanced checkpoint 2. A
separate synthetic review action accepted the revisions. Saving the accepted
30-day file advanced checkpoint 3. No model was called. These automated test
actions are not human approval events.

## Native recipe execution

All eight source functions ran inside Word: finding a unique passage, tracked
replacement, numbered clause insertion, reading comments and revisions,
changing one table cell, filling a named text control, deciding one revision
while retaining another, and saving for handoff. The comment, unrelated marker,
table value, control value and real numbering were checked in saved output.

The shared tracked file, accepted file, shared checkpoint, recipe source and
recipe result were each opened and saved independently by Microsoft Word
16.0.17928.20392. Comparisons preserved full paragraph/deletion text, revision
meaning and metadata, comment text/anchors/metadata, table shape/cell text,
control tags/titles/values, numbering semantics and shared-document identity.
The desktop task-pane test recorded its host and API requirement set, not a
full Office build number. The reopen service's build is a separate observation.

## Boundaries

The pane was driven through its actual Office.js context with DOM control
activation, not physical pointer or keyboard input. Synthetic inputs were used.
Original receipts, screenshots and files remain in private evidence custody.
The disposable VM's temporary certificate trust and profile were removed and
its prior state restored before verified deallocation.

Independent recipe success does not qualify all eight operations through the
fragment bridge. The 40-input corpus, native Mac/Word web support, interactive
repair dialogs, full document fidelity, performance and customer scale still
need their own evidence. This is a local evaluation, not an upstream or
Marketplace release. Follow the [production checklist](PRODUCTION-ADOPTION.md)
for the actual customer application.
