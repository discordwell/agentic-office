// The lines of a deck held open, by where the comparison finds a thing: a slide's are made when they are asked for, the
// same that `read` gives.
import { CONTROL_DECK_VIEW } from "@agentic-office/contracts";
import { filedSlide, type FiledDeck, type FiledSlide } from "@agentic-office/deck/as-filed";
import { bindDeckAnchors, deckAnchors } from "@agentic-office/service/core/anchors";
import type { Place } from "@agentic-office/service/core/deck-compare";
import { slideView, viewEnv } from "@agentic-office/service/core/pieces";
import { coreProps } from "@agentic-office/service/core/pml";
import { linesFrom, linesOfSlide, type Laid } from "../deck/lines.ts";
import type { DeckFile } from "../deck/open.ts";

/** As a call's reading shows a deck (place.ts). */
const SWITCHES = { ...CONTROL_DECK_VIEW, classes: false, geometry: "boxes" as const };

/** The lines of a slide, by its number from 0. */
export type SlideLines = (slide: number) => readonly Laid[];
/** A slide as its lines are made of it, by its number from 0; null for none. */
export type SlideFiled = (slide: number) => Pick<FiledSlide, "slide" | "pieces"> | null;

/** A deck beside another: the file, its slides and their lines. */
export interface Side {
  readonly file: DeckFile;
  readonly filed: SlideFiled;
  readonly lines: SlideLines;
}

export const sideIn = (file: DeckFile): Side =>
  file.open.held("deck lines", (): Side => {
    const { doc, asRead: deck } = file.side;
    const anchors = deckAnchors(deck);
    bindDeckAnchors(deck, anchors);
    const env = viewEnv({ doc, deck, anchors }, { switches: SWITCHES });
    const filed: FiledDeck = { doc, deck, lang: coreProps(doc)?.language ?? "" };
    const from = linesFrom(doc, deck);
    const [slides, made] = [new Map<number, FiledSlide>(), new Map<number, readonly Laid[]>()];
    const slideAt = (n: number): FiledSlide | null => {
      const slide = deck.slides[n];
      const its = slides.get(n) ?? (slide === undefined ? null : filedSlide(filed, slideView(env, slide, n + 1, new Map()), slide));
      if (its !== null) slides.set(n, its);
      return its;
    };
    const lines = (n: number): readonly Laid[] => {
      const its = slideAt(n);
      const all = made.get(n) ?? (its === null ? [] : linesOfSlide(from, its, deck.slides[n]?.key ?? 0, ""));
      made.set(n, all);
      return all;
    };
    return { file, filed: slideAt, lines };
  });

/** A place's line: its name and its text, and of a cell the cell's own beside its row's. */
export interface Line {
  readonly line: string | null;
  readonly text: string | null;
  readonly cell?: string;
  readonly slideId: number | null;
  readonly shape: number | null;
  /** The lines that say it; none where no line does. */
  readonly laid: readonly Laid[];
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

export const NOWHERE: Line = { line: null, text: null, slideId: null, shape: null, laid: [] };
const lineOf = (l: Laid, text = l.text, laid: readonly Laid[] = [l]): Line => ({ line: l.line, text, slideId: l.slideId, shape: l.shape, laid });

/** The lines of a chart that say this of its figures. */
const OF_CHART: Partial<Record<Place["unit"], RegExp>> = {
  "chart title": /^title:/u,
  "chart axis": /^[a-z ]*axis title:/u,
  "chart series": /^series "/u,
  "chart data": /^(?:categories:|series "|label ")/u,
};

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
  const ofChart = OF_CHART[at.unit];
  if (ofChart !== undefined) {
    const said = under("chart").filter((l) => ofChart.test(l.text));
    if (at.at === undefined) return { ...lineOf(box, "", said), text: null };
    const one = said[at.at];
    if (one === undefined) return { ...lineOf(box, "", []), text: null };
    // What somebody typed at a series' points stands in lines under its own.
    const rest = at.unit === "chart series" ? lines.slice(lines.indexOf(one) + 1) : [];
    const labels = rest.slice(0, rest.findIndex((l) => !/^label "/u.test(l.text)));
    return labels.length === 0 ? lineOf(one) : lineOf(one, [one, ...labels].map((l) => l.text).join("\n"), [one, ...labels]);
  }
  const rows = under("row");
  if (at.unit === "row") return lineOf(rows[at.at ?? 0] ?? box);
  if (at.unit === "column") return lineOf(box, `| ${rows.map((r) => r.cells?.[at.at ?? 0]?.text ?? "").join(" | ")} |`, rows);
  if (at.unit === "cell") {
    const [row, cell] = [rows[at.cell?.[0] ?? 0], rows[at.cell?.[0] ?? 0]?.cells?.[at.cell?.[1] ?? 0]];
    return row === undefined || cell === undefined ? lineOf(box, "") : { ...lineOf(row, cell.text), cell: cell.cell };
  }
  // A box of one paragraph is that paragraph's line.
  if (at.unit === "paragraph") return lineOf(under("paragraph")[at.at ?? 0] ?? box);
  return lineOf(box, whole ? together(within(lines, box)) : box.text);
}

/** The line of the same kind that stands before a place, or null for the first and for a column, which is no line. */
export function lineBefore(of: SlideLines, at: Place): string | null {
  if (at.slide === null || at.unit === "column") return null;
  if (at.unit === "slide") return at.slide === 0 ? null : lineAt(of, { ...at, slide: at.slide - 1 }).line;
  const lines = of(at.slide);
  const [own] = lineAt(of, at).laid;
  return own === undefined ? null : (lines.slice(0, lines.indexOf(own)).findLast((l) => l.kind === own.kind && l.under === own.under)?.line ?? null);
}
