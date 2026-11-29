// These are task-oriented equivalents, not an Office.js compatibility layer.
// Run within Word.run after Office.onReady. Each recipe checks its own API set.
export function requireWordApi(version: string) {
  if (typeof Office === "undefined" || !Office.context?.requirements?.isSetSupported("WordApi", version)) {
    throw new Error(`This recipe requires WordApi ${version} in the current Word host. No recipe write was queued.`);
  }
}
export async function findPassage(context: Word.RequestContext, text: string) {
  requireWordApi("1.1");
  const matches = context.document.body.search(text, { matchCase: true, matchWholeWord: false });
  matches.load("items/text"); await context.sync();
  if (matches.items.length !== 1) throw new Error("Expected one passage. Resolve missing or ambiguous text before editing.");
  return matches.items[0]!;
}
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
export async function insertNumberedClause(context: Word.RequestContext, clause: string) {
  requireWordApi("1.3");
  const paragraph = context.document.body.insertParagraph(clause, Word.InsertLocation.end);
  const list = paragraph.startNewList(); list.setLevelNumbering(0, Word.ListNumbering.arabic); await context.sync();
}
export async function readReviewContext(context: Word.RequestContext) {
  requireWordApi("1.6");
  const comments = context.document.body.getComments();
  const revisions = context.document.body.getTrackedChanges();
  comments.load("items/id,items/content,items/authorName"); revisions.load("items/author,items/text,items/type"); await context.sync();
  return { comments: comments.toJSON(), revisions: revisions.toJSON() };
}
export async function changeTableCell(context: Word.RequestContext, row: number, column: number, text: string) {
  requireWordApi("1.3");
  const table = context.document.body.tables.getFirst();
  table.getCell(row, column).body.insertText(text, Word.InsertLocation.replace); await context.sync();
}
export async function fillNamedControl(context: Word.RequestContext, tag: string, value: string) {
  requireWordApi("1.1");
  const controls = context.document.contentControls.getByTag(tag); controls.load("items/id"); await context.sync();
  if (controls.items.length !== 1) throw new Error("Expected one content control with that tag.");
  controls.items[0]!.insertText(value, Word.InsertLocation.replace); await context.sync();
}
/** Select from the current collection, inspect it with the human, then decide.
 * This object is a session-bound Word proxy, not a portable SDK revision ID. */
export async function decideRevision(context: Word.RequestContext, change: Word.TrackedChange, decision: "accept" | "reject") {
  requireWordApi("1.6");
  if (decision === "accept") change.accept(); else change.reject(); await context.sync();
}
export async function saveForHandoff(context: Word.RequestContext) {
  requireWordApi("1.1");
  context.document.save(); await context.sync();
  // Export the DOCX with Office.context.document.getFileAsync(Compressed), close
  // its file handle, then save a guarded shared checkpoint. See office/files.ts.
}
