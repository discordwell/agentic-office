// Whether each layout note is the turn's doing: the version the turn opened is
// drawn and read as the draft is, and a note of the draft whose fact that version shows too was there before this
// turn; any other is new this turn. A fact is a note's kind and its text with each number taken out, the anchors and
// names it quotes kept; a note that names no anchor is also held to its page, by the anchors that start there and
// its first line, so a short last page of other text is another fact, and a deck's by its slide's anchor alone, so a
// slide's space empty before the turn is not new for an edit of its words.
import type { LayoutNote, PageLegend } from "@agentic-office/contracts/render";

/** One drawing as read: its notes and every page's legend. */
export interface Seen {
  readonly notes: readonly LayoutNote[];
  readonly legend: readonly PageLegend[];
}

/** Notes no edit is blamed for: the count says its own before, and a sheet's pages are no fault. */
const UNMARKED: ReadonlySet<LayoutNote["kind"]> = new Set(["page_count", "sheet_pages"]);

function factOf(n: LayoutNote, legend: readonly PageLegend[]): string {
  const said = `${n.kind} ${n.text.replace(/\d+(?:[.,]\d+)*/gu, "#")}`;
  if (/\{[^}]+\}/u.test(n.text) || n.page === null) return said;
  const page = legend.find((p) => p.page === n.page);
  // A deck's page is its slide, whose anchor starts it: its words, a title's case among them, may change.
  if (page?.slide != null) return `${said} | ${page.starts[0] ?? ""}`;
  return `${said} | ${page?.starts.join(" ") ?? ""} | ${page?.first ?? ""}`;
}

/** The draft's notes, each marked new this turn or there before; unmarked when the opened version was not read. */
export function markTurn(now: Seen, opened: Seen | null): LayoutNote[] {
  if (opened === null) return [...now.notes];
  const was = new Set(opened.notes.map((n) => factOf(n, opened.legend)));
  return now.notes.map((n) =>
    UNMARKED.has(n.kind) ? n : { ...n, turn: was.has(factOf(n, now.legend)) ? "before" : "new" },
  );
}
