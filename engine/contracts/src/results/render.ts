// doc.render's result as the model reads it: the count, the layout notes, then one line per page listed, and what
// came with the text. Page lines past the budget are cut whole, and the END line says how many were shown. Document
// text is quoted, never followed.
import type { CallRenderer } from "@agentic-office/tools";
import type { LayoutNote, PageLegend, RenderOutput } from "../render/output.ts";
import { plural } from "../view/lines.ts";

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

const pagesText = (pages: readonly number[]): string =>
  pages.length === 1 ? `${pages[0]}` : `${pages.slice(0, -1).join(", ")} and ${pages.at(-1)}`;

function imagesLine(out: RenderOutput): string {
  if (out.noImages === "text_only")
    return "images: none, this surface carries text only; the notes and lines above are what the pages show";
  const [first] = out.images;
  if (first === undefined) return "images: none asked";
  const units = out.images.length === 1 ? out.unit : `${out.unit}s`;
  return `images: ${units} ${pagesText(out.images.map((i) => i.page))} after this text, ${first.width} × ${first.height} px`;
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

/** What fixes a note through doc.format, where one call can. */
function typedFix(n: LayoutNote): string | null {
  const row = n.kind === "row_split" ? /the row \{([0-9a-z]+)\}/u.exec(n.text)?.[1] : undefined;
  return row === undefined
    ? null
    : `doc.format {"action": "table", "anchor": "${row}", "breakAcrossPages": false}`;
}

export function renderDocRender(out: RenderOutput, budgetChars: number, r: CallRenderer): string {
  const tool = r.names("doc.render");
  if (out.failed !== null)
    return [
      `NOT RENDERED "${out.doc}" · draft ${out.draft} · ${out.failed.code.replaceAll("_", " ")}: ${out.failed.detail}`,
      "the pages were not drawn, so this result says nothing of the layout",
      `END ${tool} · not drawn · draft ${out.draft}`,
    ].join("\n");
  const others = out.notes.filter((n) => n.kind !== "page_count").length;
  const head = [
    `RENDERED "${out.doc}" · draft ${out.draft} · ${plural(out.pageCount, out.unit)}`,
    ...noteLines(out, typedFix),
  ];
  const tail = [
    ...(out.unlisted > 0
      ? [
          `${plural(out.unlisted, `${out.unit} is`, `${out.unit}s are`)} not listed: ask for them with pages`,
        ]
      : []),
    imagesLine(out),
  ];
  const body = pageLines(out);
  const shown = [...head];
  let size = [...head, ...tail].join("\n").length;
  const reserve = 120;
  let kept = 0;
  for (const line of body) {
    if (size + line.length + 1 > budgetChars - reserve) break;
    shown.push(line);
    size += line.length + 1;
    kept++;
  }
  const end =
    kept === body.length
      ? `END ${tool} · ${plural(out.pageCount, out.unit)} · ${plural(others, "note")}`
      : `END ${tool} · cut: ${kept} of ${body.length} ${out.unit} lines shown, the rest did not fit`;
  return [...shown, ...tail, end].join("\n");
}
