// The lines of a deck held open, by where the comparison finds a thing: a slide's are made when they are asked for, the
// same that `read` gives.
import { CONTROL_DECK_VIEW } from "@agentic-office/contracts";
import { filedSlide, type FiledDeck } from "@agentic-office/deck/as-filed";
import { bindDeckAnchors, deckAnchors } from "@agentic-office/service/core/anchors";
import type { Place } from "@agentic-office/service/core/deck-compare";
import { slideView, viewEnv } from "@agentic-office/service/core/pieces";
import { coreProps } from "@agentic-office/service/core/pml";
import { linesOfSlide, type Laid } from "./lines.ts";
import type { DeckFile } from "./open.ts";

/** As a call's reading shows a deck (place.ts). */
const SWITCHES = { ...CONTROL_DECK_VIEW, classes: false, geometry: "boxes" as const };

/** The lines of a slide, by its number from 0. */
export type SlideLines = (slide: number) => readonly Laid[];

export function linesIn({ open, side }: DeckFile): SlideLines {
  return open.held("deck lines", (): SlideLines => {
    const { doc, asRead: deck } = side;
    const anchors = deckAnchors(deck);
    bindDeckAnchors(deck, anchors);
    const env = viewEnv({ doc, deck, anchors }, { switches: SWITCHES });
    const filed: FiledDeck = { doc, deck, lang: coreProps(doc)?.language ?? "" };
    const made = new Map<number, readonly Laid[]>();
    return (n) => {
      const slide = deck.slides[n];
      if (slide === undefined) return [];
      const lines = made.get(n) ?? linesOfSlide(filedSlide(filed, slideView(env, slide, n + 1, new Map()), slide), doc, slide.key, "");
      made.set(n, lines);
      return lines;
    };
  });
}

/** A place's line: its name and its text, and of a cell the cell's own beside its row's. */
export interface Line {
  readonly line: string | null;
  readonly text: string | null;
  readonly cell?: string;
  readonly slideId: number | null;
  readonly shape: number | null;
  /** The line it is, or the first of those it is. */
  readonly laid: Laid | null;
}

/** A line that shows a reader nothing: an alt text, a chart's title or notes without words. */
const isBlank = (l: Laid): boolean => (l.kind === "alt" || l.kind === "chart" || l.kind === "notes") && /:\s*$/u.test(l.text);

const boxesIn = (lines: readonly Laid[], under: string | null): Laid[] => lines.filter((l) => l.kind === "box" && l.under === under);
/** The box at a path from the top of its slide. */
function boxAt(lines: readonly Laid[], [first = 0, ...rest]: readonly number[], under: string | null = null): Laid {
  const box = boxesIn(lines, under)[first];
  if (box === undefined) throw new Error("the slide has no such box");
  return rest.length === 0 ? box : boxAt(lines, rest, box.line);
}

/** A box's own line and every one under it, however far in. */
function within(lines: readonly Laid[], box: Laid): Laid[] {
  const from = lines.indexOf(box);
  const end = lines.findIndex((l, k) => k > from && (l.kind === "notes" || (l.kind === "box" && l.pad.length <= box.pad.length)));
  return lines.slice(from, end < 0 ? undefined : end);
}

/** Lines one under the other, as far in as they stand in the first one's. */
const together = (lines: readonly Laid[]): string =>
  lines
    .filter((l, k) => k === 0 || !isBlank(l))
    .map((l) => `${l.pad.slice(lines[0]?.pad.length ?? 0)}${l.text}`)
    .join("\n");

const NOWHERE: Line = { line: null, text: null, slideId: null, shape: null, laid: null };
const lineOf = (laid: Laid, text = laid.text): Line => ({ line: laid.line, text, slideId: laid.slideId, shape: laid.shape, laid });

/** `whole`: with all that stands in it, as something put in or taken out is said. */
export function lineAt(of: SlideLines, at: Place, whole = false): Line {
  if (at.slide === null) return NOWHERE;
  const lines = of(at.slide);
  const [head, notes] = [lines.find((l) => l.kind === "slide"), lines.find((l) => l.kind === "notes")];
  if (head === undefined || notes === undefined) throw new Error("the deck has no such slide");
  if (at.unit === "slide") return lineOf(head, whole ? together(lines) : head.text);
  const said = lines.filter((l) => l.part === "notes" && l.kind === "paragraph");
  if (at.unit === "notes") return lineOf(notes, said.map((l) => l.text).join("\n"));
  if (at.path[0] === -1) return lineOf(said[at.at ?? 0] ?? notes, said[at.at ?? 0]?.text ?? "");
  const box = boxAt(lines, at.path);
  const under = (kind: Laid["kind"]): Laid[] => lines.filter((l) => l.kind === kind && l.under === box.line);
  if (at.unit === "alt") {
    const alt = under("alt").find((l) => l.text.startsWith("alt:"));
    return alt === undefined ? lineOf(box, "alt: ") : lineOf(alt);
  }
  if (at.unit === "chart") return lineOf(box, under("chart").map((l) => l.text).join("\n"));
  const rows = under("row");
  if (at.unit === "row") return lineOf(rows[at.at ?? 0] ?? box);
  if (at.unit === "column") return lineOf(box, `| ${rows.map((r) => r.cells?.[at.at ?? 0]?.text ?? "").join(" | ")} |`);
  if (at.unit === "cell") {
    const [row, cell] = [rows[at.cell?.[0] ?? 0], rows[at.cell?.[0] ?? 0]?.cells?.[at.cell?.[1] ?? 0]];
    return row === undefined || cell === undefined ? lineOf(box, "") : { ...lineOf(row, cell.text), cell: cell.cell };
  }
  // A box of one paragraph is that paragraph's line.
  if (at.unit === "paragraph") return lineOf(under("paragraph")[at.at ?? 0] ?? box);
  return lineOf(box, whole ? together(within(lines, box)) : box.text);
}

/** The line of the same kind that stands before a place, or null for the first. */
export function lineBefore(of: SlideLines, at: Place): string | null {
  const back = (n: number | undefined): number | null => (n === undefined || n === 0 ? null : n - 1);
  if (at.slide === null) return null;
  if (at.unit === "slide") return at.slide === 0 ? null : lineAt(of, { ...at, slide: at.slide - 1 }).line;
  if (at.unit === "box") {
    const n = back(at.path.at(-1));
    return n === null ? null : lineAt(of, { ...at, path: [...at.path.slice(0, -1), n] }).line;
  }
  const n = back(at.at);
  return n === null || at.unit === "column" ? null : lineAt(of, { ...at, at: n }).line;
}
