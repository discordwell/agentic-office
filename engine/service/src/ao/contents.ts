// A save's tables of contents: update_toc, Word's Update Table, applied in a batch of its own on a turn's draft, as the
// citations are (cited.ts). The core leaves a table whose entries match its headings as it is: a no_change refusal.
import type { DocSession, ReceiptNote } from "@agentic-office/contracts";
import type { AnchorId, CallId, FileId } from "@agentic-office/types";

/** "updated": the draft's tables of contents were rebuilt; "same": each already matched; "refused": the core refused. */
export type ContentsOutcome = "updated" | "same" | "refused";

/** Entries an update with pages wrote whose page numbers no layout checked (the core's note). */
export type Unchecked = Extract<ReceiptNote, { note: "pages_unchecked" }>;

export async function updateContents(
  doc: DocSession,
  file: FileId,
  pages: ReadonlyMap<AnchorId, number> | null,
  call: CallId,
): Promise<{ readonly outcome: ContentsOutcome; readonly unchecked: Unchecked | null }> {
  const draft = doc.drafts().find((d) => d.file === file)?.draft;
  if (draft === undefined) throw new Error(`no draft of ${file} is open`);
  const listed =
    pages === null ? {} : { pages: [...pages].map(([anchor, page]) => ({ anchor, page })) };
  const out = await doc.apply(file, { base: draft, ops: [{ op: "update_toc", ...listed }] }, call);
  const r = out.result;
  if (r.outcome === "applied") {
    const note = r.notes.find((n): n is Unchecked => n.note === "pages_unchecked") ?? null;
    return { outcome: "updated", unchecked: note };
  }
  if (r.outcome === "refused")
    return { outcome: r.reason.code === "no_change" ? "same" : "refused", unchecked: null };
  throw new Error("a session in this process answered UNKNOWN");
}
