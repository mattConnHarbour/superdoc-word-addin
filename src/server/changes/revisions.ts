import type { SuperDocDocument } from "@superdoc/sdk";

export type RevisionOwners = Map<string, Set<string>>;
export async function revisionOwners(document: SuperDocDocument): Promise<RevisionOwners> {
  const owners: RevisionOwners = new Map();
  for (let offset = 0; ; offset += 100) {
    const page = await document.trackChanges.list({ offset, limit: 100 });
    if (page.total > 10_000) throw new Error("Too many tracked revisions for the Word fragment adapter.");
    for (const item of page.items) {
      const target = item.navigationTarget;
      // Only native revision IDs with an explicit body block can be translated
      // into fragment ownership. Header/footer or unresolved metadata refuses.
      if (!target || target.kind !== "block" || target.story.storyType !== "body") continue;
      const ids = [item.id, item.id.replace(/^grp:/u, ""), ...Object.values(item.wordRevisionIds ?? {}), ...Object.values(item.sourceIds ?? {}).flatMap((value) => typeof value === "string" ? [value] : Array.isArray(value) ? value : [])];
      for (const id of ids) {
        if (typeof id !== "string" || !id) continue;
        const blocks = owners.get(id) ?? new Set<string>(); blocks.add(target.blockId); owners.set(id, blocks);
      }
    }
    if (offset + page.items.length >= page.total) return owners;
    if (!page.items.length) throw new Error("The SDK returned an incomplete revision inventory.");
  }
}
