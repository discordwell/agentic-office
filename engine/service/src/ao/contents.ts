// A save's tables of contents: update_toc, Word's Update Table, applied in a batch of its own on a turn's draft, as the
// citations are (cited.ts). The core leaves a table whose entries match its headings as it is: a no_change refusal.
import type { DocSession, ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, CallId, ContentsHeld, FileId, UpdateToc } from "@agentic-office/types";
import {
  contentsBehind,
  contentsCollect,
  contentsHeld,
  DEFAULT_LIMITS,
  entriesUnpaged,
  openPackage,
} from "../core/index.ts";

/** "updated": the draft's tables of contents were rebuilt; "same": each already matched; "refused": the core refused. */
export type ContentsOutcome = "updated" | "same" | "refused";

/** Entries an update with pages wrote whose page numbers no layout checked (the core's note). */
export type Unchecked = Extract<ReceiptNote, { note: "pages_unchecked" }>;

/** What a save has to know of the file's tables of contents as they stood before it. */
export interface ContentsBefore {
  readonly held: readonly ContentsHeld[];
  /** Why each one that cannot be numbered is behind the headings of the file as it is in these bytes. */
  readonly behind: (now: Uint8Array) => string[];
}

export function contentsBefore(bytes: Uint8Array): ContentsBefore {
  const was = openPackage(bytes, DEFAULT_LIMITS);
  if (!was.ok) return { held: [], behind: () => [] };
  return {
    held: contentsHeld(was.doc),
    behind: (now) => {
      const r = openPackage(now, DEFAULT_LIMITS);
      return r.ok ? contentsBehind(was.doc, r.doc) : [];
    },
  };
}

/** The entries of these bytes' tables of contents that show no page number beside others that do. */
export function contentsUnpaged(bytes: Uint8Array): string[] {
  const r = openPackage(bytes, DEFAULT_LIMITS);
  return r.ok ? entriesUnpaged(r.doc) : [];
}

/** A file's tables of contents as a receipt names them, and what they are brought to. */
export interface ContentsNamed {
  readonly list: string;
  readonly of: string;
  /** Their page numbers. */
  readonly pages: string;
}

export function contentsNamed(bytes: Uint8Array): ContentsNamed {
  const r = openPackage(bytes, DEFAULT_LIMITS);
  const kinds = r.ok ? contentsCollect(r.doc) : [];
  if (!kinds.includes("captions")) return { list: "table of contents", of: "headings", pages: "table of contents' page numbers" };
  return kinds.length === 1
    ? { list: "list of captions", of: "captions", pages: "list of captions' page numbers" }
    : {
        list: "table of contents, with the list of captions,",
        of: "headings and captions",
        pages: "page numbers in the table of contents and the list of captions",
      };
}

export interface ContentsUpdate {
  readonly outcome: ContentsOutcome;
  readonly unchecked: Unchecked | null;
  /** The blocks an update wrote; none for another outcome. */
  readonly wrote: readonly AnchorId[];
  /** Why the core refused; null for another outcome. */
  readonly reason: RefusalReason | null;
}

export async function updateContents(
  doc: DocSession,
  file: FileId,
  held: readonly ContentsHeld[],
  pages: ReadonlyMap<AnchorId, number> | { readonly numbers: NonNullable<UpdateToc["numbers"]> } | null,
  call: CallId,
): Promise<ContentsUpdate> {
  const draft = doc.drafts().find((d) => d.file === file)?.draft;
  if (draft === undefined) throw new Error(`no draft of ${file} is open`);
  const listed =
    pages === null ? {} : "numbers" in pages ? pages : { pages: [...pages].map(([anchor, page]) => ({ anchor, page })) };
  const out = await doc.apply(file, { base: draft, ops: [{ op: "update_toc", held, ...listed }] }, call);
  const r = out.result;
  if (r.outcome === "applied") {
    const note = r.notes.find((n): n is Unchecked => n.note === "pages_unchecked") ?? null;
    return { outcome: "updated", unchecked: note, wrote: r.changed.map((u) => u.anchor), reason: null };
  }
  if (r.outcome === "refused") {
    const same = r.reason.code === "no_change";
    return { outcome: same ? "same" : "refused", unchecked: null, wrote: [], reason: same ? null : r.reason };
  }
  throw new Error("a session in this process answered UNKNOWN");
}
