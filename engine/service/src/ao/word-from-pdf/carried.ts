// What became of a PDF's running heads and feet: the pieces the Word file's headers and footers hold, each with the
// words of the line that must hold it, which the count checks (count.ts), and those left out, which the receipt names.
import type { OnPage } from "./count.ts";
import { shapeOf, totalOf } from "./head-lines.ts";
import { shownOn } from "./head-slots.ts";
import type { Piece, Running } from "./running.ts";
import type { Section } from "./sections.ts";
import type { Strand } from "./strands.ts";
import type { NotCarried } from "./types.ts";

/** Words of a page's head or foot, and what of a header or a footer holds them, "#" for a field. */
export interface HeldWords extends OnPage {
  readonly shape: string;
}

/** What the receipt says of the headers and footers. */
export interface HeadsSaid {
  /** Their words, each once, and the first of each form of page number. */
  readonly words: readonly string[];
  readonly numbers: readonly string[];
  /** How many sections have a header or footer of their own, one that is not as the section before's. */
  readonly own: number;
  /** The first page of the file has none, or its own; null where it is as the others. */
  readonly first: "none" | "own" | null;
  /** Its even pages have their own. */
  readonly even: boolean;
  /** Pages whose header or footer holds what the PDF's page does not have. */
  readonly added: readonly number[];
  /** Counts of pages printed after a number that are not the file's: typed words. */
  readonly typed: readonly string[];
}

export interface Carried {
  readonly held: readonly HeldWords[];
  readonly heads: HeadsSaid | null;
  readonly left: Pick<NotCarried, "running" | "numbered" | "numberedAs">;
  /** The pieces left out, with whether they are numbers that count the pages. */
  readonly out: readonly { readonly piece: Piece; readonly counts: boolean }[];
}

const all = (s: Section): readonly Strand[] => [...s.slots.usual, ...(s.slots.first ?? []), ...(s.slots.even ?? [])];
/** How far down the page a strand stands, heads before feet. */
const rank = (s: Strand): number => (s.side === "head" ? Math.round(s.off) : 1e5 - Math.round(s.off));
const once = (xs: readonly string[]): string[] => [...new Set(xs)];

/** `file`: how many pages the PDF has. */
export function carriedIn(running: Running, strands: readonly Strand[], sections: readonly Section[], file: number): Carried {
  const sectionOf = new Map(sections.flatMap((s) => s.pages.map((p) => [p, s] as const)));
  const held = new Map<Piece, HeldWords>();
  for (const strand of strands)
    for (const [page, piece] of strand.pages) {
      // A page with no body is none of the Word file's: its head is one of a section that shows it.
      const own = sectionOf.get(page);
      const section = own === undefined ? sections.find((s) => all(s).includes(strand)) : shownOn(own, page).includes(strand) ? own : undefined;
      if (section !== undefined) held.set(piece, { page, text: piece.text, shape: shapeOf(strand, { file, section: section.pages }) });
    }
  const out = running.parts.flatMap((part) => part.pieces.filter((p) => !held.has(p)).map((piece) => ({ piece, counts: part.counts !== null })));
  const numbers = out.filter((o) => o.counts).map((o) => o.piece);
  return {
    held: [...held.values()],
    heads: headsSaid(strands, sections, file),
    left: {
      running: once(out.filter((o) => !o.counts).map((o) => o.piece.text)),
      numbered: [...new Set(numbers.map((p) => p.page))].sort((a, b) => a - b),
      numberedAs: numbers.find((p) => /\p{L}/u.test(p.text))?.text ?? null,
    },
    out,
  };
}

function headsSaid(strands: readonly Strand[], sections: readonly Section[], file: number): HeadsSaid | null {
  const shown = strands
    .filter((s) => sections.some((x) => all(x).includes(s)))
    .sort((a, b) => rank(a) - rank(b) || a.span[0] - b.span[0]);
  if (shown.length === 0) return null;
  const [first] = sections;
  const keys = sections.map((s) => all(s).map((x) => strands.indexOf(x)).sort((a, b) => a - b).join());
  return {
    words: once(shown.filter((s) => s.number === null).map((s) => s.text)),
    numbers: [...new Map(shown.filter((s) => s.number !== null).map((s) => [`${s.number?.before}|${s.number?.roman}`, s.text])).values()],
    own: keys.filter((k, i) => i > 0 && k !== keys[i - 1]).length + 1,
    first: first?.slots.first == null ? null : first.slots.first.length === 0 ? "none" : "own",
    even: sections.some((s) => s.slots.even !== null),
    added: sections.flatMap((s) => s.pages.filter((p) => shownOn(s, p).some((x) => !x.pages.has(p)))),
    typed: once(
      sections.flatMap((s) =>
        all(s).flatMap((x) =>
          x.number?.total != null && totalOf(x.number, { file, section: s.pages }) === null ? [`${x.number.total.between}${x.number.total.value}`.trim()] : [],
        ),
      ),
    ),
  };
}
