// doc.render's result as the model reads it: the count, the layout notes, then one line per page listed, and what
// came with the text. Page lines past the budget are cut whole, and the END line says how many were shown. Document
// text is quoted, never followed.
import type { LayoutNote, PageLegend, RenderOutput } from "../render/output.ts";

/** The longest quote of a page's first or last line. */
const QUOTE = 80;

const quoted = (text: string | null): string =>
  text === null
    ? "no text"
    : JSON.stringify(text.length > QUOTE ? `${text.slice(0, QUOTE)}…` : text);

function pageLine(out: RenderOutput, p: PageLegend): string {
  const starts =
    p.starts.length === 0
      ? "no block starts here"
      : `starts ${p.starts.map((a) => `{${a}}`).join(" ")}`;
  const text = p.first === null ? "no text" : `${quoted(p.first)} … ${quoted(p.last)}`;
  const of = `${out.unit} ${p.page} of ${out.pageCount}`;
  const s = p.slide;
  const which =
    s === null || s.number === p.page
      ? of
      : `slide ${s.number}, drawn as page ${p.page} of ${out.pageCount}`;
  return `${which}${s?.hidden === true ? " · hidden" : ""} · ${text} · ${starts}`;
}

const MARK = { new: " · new this turn", before: " · there before this turn" } as const;

/**
 * The layout notes as lines, each with whether the turn made it, and a line when only the count applies. `fix`: the
 * words that fix a note of its kind where the reader edits. A note there before the turn gives no fix, since a fix
 * there invites a change nobody asked for.
 */
export function noteLines(
  out: RenderOutput,
  fix: (n: LayoutNote) => string | null = () => null,
): string[] {
  const others = out.notes.filter((n) => n.kind !== "page_count").length;
  const fixed = (n: LayoutNote): string => {
    const f = fix(n);
    if (f === null) return "";
    return n.turn === "before"
      ? " · leave it unless the request is about the look"
      : ` · fix: ${f}`;
  };
  return [
    ...out.notes.map(
      (n) => `note: ${n.text}${n.turn === undefined ? "" : MARK[n.turn]}${fixed(n)}`,
    ),
    ...(others === 0 ? ["note: none of the other layout notes applies"] : []),
  ];
}

/** One line per page the legend lists. */
export const pageLines = (out: RenderOutput): string[] => out.legend.map((p) => pageLine(out, p));
