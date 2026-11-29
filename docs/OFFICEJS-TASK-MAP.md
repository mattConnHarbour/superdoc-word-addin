# Office.js to SuperDoc: eight document tasks

Choose by task and host. This is a task map, not an Office.js compatibility layer. Word proxies, SDK targets and review IDs are different. Your application owns identity, authorization, model calls, persistence and human approval.

Pinned dependencies: @superdoc/sdk 2.33.0; browser editor superdoc 2.36.0.

SDK execution, browser workspace checks and native Word execution are separate. The November 29 Windows Word evaluation records eight Office.js recipe passes and one scripted shared workflow; read the dated proof for its source and host limits. Adapter support is narrower than either API. Check current CI results with the source revision you use.

Start with [Run a tracked edit in Word](../README.md#run-a-tracked-edit-in-word). The shared connector demonstrates a tracked body-paragraph replacement and saved checkpoint handoff. The eight SDK recipes and eight independent Office.js recipes are separate evidence, not eight connector migrations.

## Find your task

| Office.js member | Task and SDK operation |
| --- | --- |
| `Body.search`, `RangeCollection.load`, `RequestContext.sync` | [Find one passage in the current document](#find-passage): `doc.query.match` |
| `Document.changeTrackingMode`, `Range.insertText` | [Propose a replacement as tracked edits](#tracked-replacement): `doc.query.match`, `doc.replace` |
| `Body.insertParagraph`, `Paragraph.startNewList`, `List.setLevelNumbering` | [Insert a clause with real numbering](#numbered-clause): `doc.insert` |
| `Body.getComments`, `Body.getTrackedChanges` | [Read comments and tracked revisions for the customer's model](#review-context): `doc.comments.list`, `doc.trackChanges.list` |
| `TableCollection.getFirst`, `Table.getCell`, `Body.insertText` | [Update one table cell](#table-cell): `doc.tables.setCellText` |
| `ContentControlCollection.getByTag`, `ContentControl.insertText` | [Fill one content control by its tag](#named-control): `doc.contentControls.list`, `doc.contentControls.text.setValue` |
| `TrackedChange.accept`, `TrackedChange.reject` | [Accept or reject a specific revision after human review](#decide-revision): `doc.trackChanges.decide` |
| `Document.save`, `Office.context.document.getFileAsync` | [Save a DOCX and continue at a guarded checkpoint](#save-handoff): `doc.save` |

## Run and inspect the result

From the repository root, run `pnpm install --frozen-lockfile`, then `pnpm demo:tasks --out .tmp/task-map-output`. The walkthrough requires no model key, Office installation or certificate trust. It creates synthetic input, tracked and final DOCX outputs plus a verification receipt in a new directory. It refuses to overwrite an existing output directory. Inspect the files before adapting the code to private documents.

Run `pnpm typecheck`, `pnpm test`, `pnpm test:native`, `pnpm build` and `pnpm test:browser` for the full reference checks. The native-named suite executes the SDK, not Microsoft Word.

Read the [dated native Word evaluation](NATIVE-WORD-QUALIFICATION.md), [shared workflow and limits](SHARED-WORKFLOW.md), [SDK source](../src/recipes/sdk.ts), [Office.js source](../src/recipes/office.ts) and [executable walkthrough](../src/recipes/walkthrough.ts). Function snippets below use helpers from their complete source files.

## Port the lifecycle deliberately

| Concern | Word add-in | SuperDoc SDK / shared reference |
| --- | --- | --- |
| Session | Use Office.onReady and Word.run. Load properties and await context.sync. | Open a document with createSuperDocClient. Await each document operation and inspect its receipt. There is no context.sync equivalent. |
| Target | Keep Word proxies within their host lifetime. | Resolve targets from the current SDK document. Re-query after an edit or checkpoint change. |
| Review | A host write may have already occurred when a later sync fails. | Inspect operation receipts. A failed later operation does not undo earlier successful operations. The shared reference prepares a separate proposal before apply. |
| Cleanup | Close every compressed-file handle, including on failure. | Close/discard the in-memory document and dispose the client in finally. The walkthrough demonstrates this lifecycle. |
| Handoff | Export DOCX, preserving the user's file and native review state. | Bind the saved checkpoint to document identity and expected revision. An unknown native write holds for inspection, never automatic replay. |

<a id="find-passage"></a>
## Find one passage in the current document

Task ID: `find-passage`. Office host: WordApi 1.1. [Microsoft API reference](https://learn.microsoft.com/javascript/api/word/word.body#word-word-body-search-member(1)).

**Different semantics:** Word returns a session-bound Range proxy after load/sync. The SDK returns a target for the current document revision. Neither is a portable cross-surface address. These examples use case-sensitive literal substring matching; search flags are not copied implicitly between APIs.

**Before calling:** Use the current document and require one unambiguous text match. Re-resolve after edits; do not pass Word paragraph indices to the SDK.

**Expected result:** One current target is returned without changing the document.

**Failure and recovery:** Zero or multiple matches: ask the application or reviewer to disambiguate. Do not choose the first result silently.

**Word fragment bridge:** Read-only; Word proxy and SDK targets are different.

**Agent route:** superdoc_inspect or superdoc_api_call doc.query.match.

**Executable checks:** Single-match resolution; Missing and ambiguous matches refuse without changing text. SDK checks are in [recipes.native.ts](../test/recipes.native.ts); guard checks are in [recipe-guards.test.ts](../test/recipe-guards.test.ts). These checks do not establish native Word execution.

### Office.js

```ts
export async function findPassage(context: Word.RequestContext, text: string) {
  requireWordApi("1.1");
  const matches = context.document.body.search(text, { matchCase: true, matchWholeWord: false });
  matches.load("items/text"); await context.sync();
  if (matches.items.length !== 1) throw new Error("Expected one passage. Resolve missing or ambiguous text before editing.");
  return matches.items[0]!;
}
```

### SuperDoc Node.js SDK

```ts
export async function findPassage(document: SuperDocDocument, text: string) {
  const result = await document.query.match({ select: { type: "text", pattern: text, mode: "contains", caseSensitive: true, wholeWord: false }, require: "all" });
  const item = result.items[0];
  if (result.items.length !== 1 || !item || item.matchKind !== "text") throw new Error("Expected one passage. Resolve missing or ambiguous text before editing.");
  return item.target;
}
```

<a id="tracked-replacement"></a>
## Propose a replacement as tracked edits

Task ID: `tracked-replacement`. Office host: WordApi 1.4. [Microsoft API reference](https://learn.microsoft.com/javascript/api/word/word.document#word-word-document-changetrackingmode-member).

**Different semantics:** Word changes tracking mode around a host write. The SDK requests changeMode: tracked on the operation and returns a receipt. Applying a proposal does not accept its revisions.

**Before calling:** Resolve a unique current target. Keep the application's tracked-only agent policy and recheck the source before applying a reviewed proposal.

**Expected result:** The proposed replacement has native insertion/deletion markup in the saved DOCX.

**Failure and recovery:** A failed receipt is not success. After a partial or uncertain Word write, inspect the current file; never replay the replacement unchanged or disable tracking as a fallback.

**Word fragment bridge:** Body paragraphs and tables with resolved revision ownership; protected fragments refuse.

**Agent route:** superdoc_perform_action or superdoc_api_call, enforced tracked.

**Executable checks:** Saved insertion and deletion markup; Tracked-only policy refusal; Decline preserves the source. SDK checks are in [recipes.native.ts](../test/recipes.native.ts); guard checks are in [recipe-guards.test.ts](../test/recipe-guards.test.ts). These checks do not establish native Word execution.

### Office.js

```ts
export async function replaceTracked(context: Word.RequestContext, text: string, replacement: string) {
  requireWordApi("1.4");
  const range = await findPassage(context, text);
  context.document.load("changeTrackingMode"); await context.sync();
  const previous = context.document.changeTrackingMode;
  try {
    context.document.changeTrackingMode = Word.ChangeTrackingMode.trackAll;
    range.insertText(replacement, Word.InsertLocation.replace); await context.sync();
  } finally { context.document.changeTrackingMode = previous; await context.sync(); }
}
```

### SuperDoc Node.js SDK

```ts
export async function replaceTracked(document: SuperDocDocument, text: string, replacement: string): Promise<Awaited<ReturnType<SuperDocDocument["replace"]>>> {
  const target = await findPassage(document, text);
  const result = await document.replace({ target, text: replacement, changeMode: "tracked" });
  assertToolSucceeded(result); return result;
}
```

<a id="numbered-clause"></a>
## Insert a clause with real numbering

Task ID: `numbered-clause`. Office host: WordApi 1.3. [Microsoft API reference](https://learn.microsoft.com/javascript/api/word/word.paragraph#word-word-paragraph-startnewlist-member(1)).

**Different semantics:** The Word recipe creates a new numbered list. The SDK recipe converts a one-item Markdown list. Neither recipe continues an existing legal numbering scheme or guarantees identical list definitions.

**Before calling:** Use a new list for this recipe. Inspect conversion diagnostics and numbering definitions before relying on a document-specific clause hierarchy.

**Expected result:** The saved DOCX contains real numbering properties, rather than a typed number prefix.

**Failure and recovery:** If the change needs package-wide numbering definitions that the fragment adapter cannot carry, stop and use the separately reviewed output. Do not replace the entire Word document automatically.

**Word fragment bridge:** Numbering changes may require unsupported package-wide definitions; do not assume fragment support.

**Agent route:** superdoc_api_call doc.insert; inspect conversion diagnostics.

**Executable checks:** Numbering markup in saved DOCX; Saved output reopens. SDK checks are in [recipes.native.ts](../test/recipes.native.ts); guard checks are in [recipe-guards.test.ts](../test/recipe-guards.test.ts). These checks do not establish native Word execution.

### Office.js

```ts
export async function insertNumberedClause(context: Word.RequestContext, clause: string) {
  requireWordApi("1.3");
  const paragraph = context.document.body.insertParagraph(clause, Word.InsertLocation.end);
  const list = paragraph.startNewList(); list.setLevelNumbering(0, Word.ListNumbering.arabic); await context.sync();
}
```

### SuperDoc Node.js SDK

```ts
export async function insertNumberedClause(document: SuperDocDocument, clause: string): Promise<Awaited<ReturnType<SuperDocDocument["insert"]>>> {
  const result = await document.insert({ type: "markdown", value: `1. ${clause}`, changeMode: "tracked" });
  assertToolSucceeded(result); return result;
}
```

<a id="review-context"></a>
## Read comments and tracked revisions for the customer's model

Task ID: `review-context`. Office host: WordApi 1.6. [Microsoft API reference](https://learn.microsoft.com/javascript/api/word/word.body#word-word-body-getcomments-member(1)).

**Different semantics:** The Word recipe reads the body story's host collections. The SDK recipe pages document review collections. Their scope, IDs, ordering and text projections are not assumed equal.

**Before calling:** Give review context to your own model under your application's privacy and token limits. Keep comment and revision IDs attached to their source surface.

**Expected result:** The SDK recipe returns complete review context within its 1,000-item budget, or refuses incomplete context.

**Failure and recovery:** Refuse empty intermediate pages and over-budget collections. Ask for narrower context instead of presenting a truncated list as complete.

**Word fragment bridge:** Read-only context is separate from comment mutation, which this adapter refuses.

**Agent route:** superdoc_api_call doc.comments.list and doc.trackChanges.list.

**Executable checks:** Comments and revisions read; Comment survives save/reopen; Pagination and budget negative controls. SDK checks are in [recipes.native.ts](../test/recipes.native.ts); guard checks are in [recipe-guards.test.ts](../test/recipe-guards.test.ts). These checks do not establish native Word execution.

### Office.js

```ts
export async function readReviewContext(context: Word.RequestContext) {
  requireWordApi("1.6");
  const comments = context.document.body.getComments();
  const revisions = context.document.body.getTrackedChanges();
  comments.load("items/id,items/content,items/authorName"); revisions.load("items/author,items/text,items/type"); await context.sync();
  return { comments: comments.toJSON(), revisions: revisions.toJSON() };
}
```

### SuperDoc Node.js SDK

```ts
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
```

<a id="table-cell"></a>
## Update one table cell

Task ID: `table-cell`. Office host: WordApi 1.3. [Microsoft API reference](https://learn.microsoft.com/javascript/api/word/word.table#word-word-table-getcell-member(1)).

**Different semantics:** The Word example uses the first table; the SDK requires an application-selected table node ID. The SDK call is a direct operation, not a tracked text replacement. The bridge applies a containing-table fragment, not a cell-level Word patch.

**Before calling:** Select the intended table and validate zero-based row/column coordinates. Use a separate authorized action for direct edits; this reference's tracked-only agent cannot silently perform them.

**Expected result:** The intended cell value survives export and reopen.

**Failure and recovery:** Missing table or invalid coordinates: resolve the table again and reconsider the action. Preserve the original file and inspect an uncertain native write before doing anything else.

**Word fragment bridge:** The containing body table is the fragment unit, not a cell-level Word patch.

**Agent route:** Only expose direct-only actions through separately authorized application policy.

**Executable checks:** Cell value survives save/reopen; Invalid cell coordinates refuse. SDK checks are in [recipes.native.ts](../test/recipes.native.ts); guard checks are in [recipe-guards.test.ts](../test/recipe-guards.test.ts). These checks do not establish native Word execution.

### Office.js

```ts
export async function changeTableCell(context: Word.RequestContext, row: number, column: number, text: string) {
  requireWordApi("1.3");
  const table = context.document.body.tables.getFirst();
  table.getCell(row, column).body.insertText(text, Word.InsertLocation.replace); await context.sync();
}
```

### SuperDoc Node.js SDK

```ts
export async function changeTableCell(document: SuperDocDocument, tableId: string, row: number, column: number, text: string): Promise<Awaited<ReturnType<SuperDocDocument["tables"]["setCellText"]>>> {
  const result = await document.tables.setCellText({ nodeId: tableId, rowIndex: row, columnIndex: column, text });
  assertToolSucceeded(result); return result;
}
```

<a id="named-control"></a>
## Fill one content control by its tag

Task ID: `named-control`. Office host: WordApi 1.1. [Microsoft API reference](https://learn.microsoft.com/javascript/api/word/word.contentcontrolcollection#word-word-contentcontrolcollection-getbytag-member(1)).

**Different semantics:** A content-control tag is not necessarily unique. These recipes require one match and operate on a plain-text control; they do not map every subtype, XML binding or repeating section.

**Before calling:** Require one current tag match and a supported text control. This direct SDK action needs separate application authorization. Content-control fragments are not qualified by this reference.

**Expected result:** The one selected control contains the intended value after export/reopen.

**Failure and recovery:** Missing or duplicate tag: stop before mutation and ask the application to identify the control. Stay in native Office.js for Word features outside the bridge's qualified subset.

**Word fragment bridge:** Not qualified for content-control fragments; native Office.js remains available in Word.

**Agent route:** Only expose direct-only actions through separately authorized application policy.

**Executable checks:** Plain-text control value survives save/reopen; Missing and duplicate tags refuse. SDK checks are in [recipes.native.ts](../test/recipes.native.ts); guard checks are in [recipe-guards.test.ts](../test/recipe-guards.test.ts). These checks do not establish native Word execution.

### Office.js

```ts
export async function fillNamedControl(context: Word.RequestContext, tag: string, value: string) {
  requireWordApi("1.1");
  const controls = context.document.contentControls.getByTag(tag); controls.load("items/id"); await context.sync();
  if (controls.items.length !== 1) throw new Error("Expected one content control with that tag.");
  controls.items[0]!.insertText(value, Word.InsertLocation.replace); await context.sync();
}
```

### SuperDoc Node.js SDK

```ts
export async function fillNamedControl(document: SuperDocDocument, tag: string, value: string): Promise<Awaited<ReturnType<SuperDocDocument["contentControls"]["text"]["setValue"]>>> {
  const controls = await document.contentControls.list({ tag, limit: 2 });
  const control = controls.items[0];
  if (controls.total !== 1 || !control) throw new Error("Expected one content control with that tag.");
  const result = await document.contentControls.text.setValue({ target: control.target, value });
  assertToolSucceeded(result); return result;
}
```

<a id="decide-revision"></a>
## Accept or reject a specific revision after human review

Task ID: `decide-revision`. Office host: WordApi 1.6. [Microsoft API reference](https://learn.microsoft.com/javascript/api/word/word.trackedchange).

**Different semantics:** Word uses a current TrackedChange proxy. The SDK uses its own revision ID. A human approving a proposed edit is a different decision from accepting that edit's tracked revisions.

**Before calling:** Show the current revision to the reviewer, record the decision through the application, and revalidate its source. Keep this action outside the reference's tracked-only agent tools.

**Expected result:** Only the selected revision is decided; other pending revisions remain for review.

**Failure and recovery:** Missing or stale revision: refresh the review list and obtain the intended decision. Do not switch to accept-all or infer approval from a model response.

**Word fragment bridge:** Separate human action, never proposal approval; SDK IDs and Word proxies are not interchangeable.

**Agent route:** Refused by this reference's tracked-only agent policy.

**Executable checks:** Selected revision removed; Other revisions retained; Missing revision refuses. SDK checks are in [recipes.native.ts](../test/recipes.native.ts); guard checks are in [recipe-guards.test.ts](../test/recipe-guards.test.ts). These checks do not establish native Word execution.

### Office.js

```ts
export async function decideRevision(context: Word.RequestContext, change: Word.TrackedChange, decision: "accept" | "reject") {
  requireWordApi("1.6");
  if (decision === "accept") change.accept(); else change.reject(); await context.sync();
}
```

### SuperDoc Node.js SDK

```ts
export async function decideRevision(document: SuperDocDocument, revisionId: string, decision: "accept" | "reject"): Promise<Awaited<ReturnType<SuperDocDocument["trackChanges"]["decide"]>>> {
  const result = await document.trackChanges.decide({ target: { kind: "id", id: revisionId }, decision });
  assertToolSucceeded(result); return result;
}
```

<a id="save-handoff"></a>
## Save a DOCX and continue at a guarded checkpoint

Task ID: `save-handoff`. Office host: WordApi 1.1 plus CompressedFile 1.1 for desktop export. [Microsoft API reference](https://learn.microsoft.com/office/dev/add-ins/develop/get-the-whole-document-from-an-add-in-for-powerpoint-or-word).

**Different semantics:** Word save does not return DOCX bytes. Desktop compressed-file export needs its own host capability and file-handle cleanup. SDK save writes a caller-selected path. Neither operation itself performs cross-surface synchronization.

**Before calling:** The application chooses paths, persistence and identity. Export Word's compressed file, close its handle, then use the shared document identity and expected revision when saving a checkpoint.

**Expected result:** A separate saved DOCX reopens with the expected content; stale checkpoints cannot overwrite a newer revision.

**Failure and recovery:** On an unknown save outcome, read the saved file and shared checkpoint before retrying. A reference server restart loses in-memory sessions, so preserve downloaded files first.

**Word fragment bridge:** Manual snapshot handoff with document identity and revision guard, not live coauthoring.

**Agent route:** Application owns persistence and file paths; not model-selected.

**Executable checks:** Saved-output reopen and source hash; Stale checkpoint refusal; Duplicate completion does not replay a write. SDK checks are in [recipes.native.ts](../test/recipes.native.ts); guard checks are in [recipe-guards.test.ts](../test/recipe-guards.test.ts). These checks do not establish native Word execution.

### Office.js

```ts
export async function saveForHandoff(context: Word.RequestContext) {
  requireWordApi("1.1");
  context.document.save(); await context.sync();
  // Export the DOCX with Office.context.document.getFileAsync(Compressed), close
  // its file handle, then save a guarded shared checkpoint. See office/files.ts.
}
```

### SuperDoc Node.js SDK

```ts
export async function saveForHandoff(document: SuperDocDocument, applicationOutputPath: string): Promise<Awaited<ReturnType<SuperDocDocument["save"]>>> {
  return document.save({ out: applicationOutputPath });
}
```

## Capability does not mean bridge support

Headers, footers, sections, document-wide styles, comment mutation, protected fragments and unresolved revision ownership refuse in this reference's Word fragment bridge. That is not a claim that Office.js or SuperDoc cannot perform those tasks independently. Content-control fragments remain unqualified. Use native Word for Word-only host UI, selection and host features; use the SDK for deterministic jobs without an open Word window. Keep application authorization and review policy on both surfaces.

## Official references

- [SuperDoc Node.js SDK](https://docs.superdoc.dev/agents/automation/node-sdk/)
- [Word API programming overview](https://learn.microsoft.com/office/dev/add-ins/word/word-add-ins-programming-overview)
- [Office API lifecycle](https://learn.microsoft.com/office/dev/add-ins/develop/application-specific-api-model)
- [Word requirement sets](https://learn.microsoft.com/javascript/api/requirement-sets/word/word-api-requirement-sets)

Generated from recipes/tasks.json and both recipe source files with `pnpm task-map`. The local searchable HTML and JSON use the same inputs. Do not maintain a divergent support table.
