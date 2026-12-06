// pages.md: the draft's pages as doc.render draws them, written in the document's
// folder beside the files the agent edits, so a folder turn reads the page facts a typed turn gets from doc.render:
// the count against the version the turn opened, each layout note with whether the turn made it, and each page's first
// and last line. A host that reaches no converter when the turn opens writes no pages.md.
import type { DocSession } from "@agentic-office/contracts";
import type {
  LayoutNote,
  LayoutNoteKind,
  RenderOutput,
} from "@agentic-office/contracts/render";
import { noteLines, pageLines } from "@agentic-office/contracts/results";
import type { CallId, FileId } from "@agentic-office/types";

/** What fixes a note of its kind, in the folder's own words. */
const FIX: Partial<Record<LayoutNoteKind, string>> = {
  heading_at_page_end:
    "keep with next on its style's line in styles.md, or [keep with next] on its line",
  caption_at_page_end: "[keep with next] on its line, or on its style's line in styles.md",
  lead_not_kept: "[keep with next] on its line, or on its style's line in styles.md",
  table_split: "[kept on one page] before the table's ⟦table⟧ line",
  row_split: "[rows not split] before the table's ⟦table⟧ line",
  tight_after_table: "space before on its line, as [8 pt before]",
  short_last_page:
    "less space in styles.md, or fewer lines where the request lets the words change",
};
const fixOf = (n: LayoutNote): string | null => FIX[n.kind] ?? null;

function pagesText(out: RenderOutput): string {
  const unlisted =
    out.unlisted > 0 ? [`${out.unlisted} more ${out.unit}s are not listed here.`] : [];
  return [
    `# The pages of ${out.doc} at draft ${out.draft}, as the converter draws them, not Word`,
    "",
    ...noteLines(out, fixOf),
    "",
    ...pageLines(out),
    ...unlisted,
    "",
  ].join("\n");
}

const notDrawn = (why: string): string =>
  `# The pages, not drawn\n\nThe draft's pages were not drawn: ${why}. This file says nothing of the layout.\n`;

/** pages.md's text, and the draft it draws; null when nothing was drawn. */
export interface DrawnPages {
  readonly text: string;
  readonly draft: number | null;
  /**
   * Its note lines that this turn made, and the count when it grew: a save shows them, and holds its turn open for
   * one it has not shown.
   */
  readonly fresh: readonly string[];
}

/** The notes the turn made, and the page count when the turn made it larger, as pages.md prints them. */
function freshLines(out: RenderOutput): string[] {
  const grew = out.before !== null && out.pageCount > out.before;
  const fresh = out.notes.filter((n) => n.turn === "new" || (grew && n.kind === "page_count"));
  const none = noteLines({ ...out, notes: [] });
  return fresh.length === 0
    ? []
    : noteLines({ ...out, notes: fresh }, fixOf).filter((l) => !none.includes(l));
}

/**
 * pages.md for the document's draft; null when the host reached no converter and the turn has no pages.md. `had`: the
 * turn's folder has pages.md, which a later rendering must keep, since the file set is fixed for the turn.
 */
export async function drawnPages(
  doc: DocSession,
  file: FileId,
  call: CallId,
  had: boolean,
): Promise<DrawnPages | null> {
  const r = await doc.render({ doc: file }, call, { images: false });
  if ("outcome" in r)
    return had
      ? { text: notDrawn(r.reason.code.replaceAll("_", " ")), draft: null, fresh: [] }
      : null;
  const failed = r.output.failed;
  if (failed === null)
    return { text: pagesText(r.output), draft: r.output.draft, fresh: freshLines(r.output) };
  if (!had && failed.code === "unreachable") return null;
  const why = `${failed.code.replaceAll("_", " ")}: ${failed.detail}`;
  return { text: notDrawn(why), draft: null, fresh: [] };
}
