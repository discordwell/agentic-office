// The line that a place of a deck has in the folder's notation, with its name and the shape it stands in.
import { CONTROL_DECK_VIEW, type PieceView, type SlideView } from "@agentic-office/contracts";
import { boxText } from "@agentic-office/contracts/deck-view";
import { cellText, chartLines, labelOf, oneLine, ownWords } from "@agentic-office/service/ao/deck";
import type { Place } from "@agentic-office/service/core/deck-compare";
import { deckAnchors, bindDeckAnchors } from "@agentic-office/service/core/anchors";
import { slideView, viewEnv, type ViewEnv } from "@agentic-office/service/core/pieces";
import type { DeckFile } from "./open.ts";

const SWITCHES = { ...CONTROL_DECK_VIEW, classes: false, geometry: "boxes" as const };

const pad = (depth: number, s: string): string => `${"  ".repeat(depth)}${s}`;
/** A chart's lines without what ao finds wrong with it, which is an agent's concern. */
const linesOfChart = (c: NonNullable<PieceView["chart"]>, depth: number): string[] => chartLines(c).filter((l) => !l.startsWith("⚑")).map((l) => pad(depth, l));

export interface DeckLines {
  readonly env: ViewEnv;
  slide(n: number): SlideView;
}

function linesOf({ open, side }: DeckFile): DeckLines {
  return open.held("deck lines", () => {
    const { doc, deck } = side;
    const anchors = deckAnchors(deck);
    bindDeckAnchors(deck, anchors);
    const env = viewEnv({ doc, deck, anchors }, { switches: SWITCHES });
    const slides = new Map<number, SlideView>();
    return {
      env,
      slide(n) {
        const had = slides.get(n);
        if (had !== undefined) return had;
        const slide = deck.slides[n];
        if (slide === undefined) throw new Error(`the deck has no slide ${n + 1}`);
        const made = slideView(env, slide, n + 1, new Map());
        slides.set(n, made);
        return made;
      },
    };
  });
}

/** A place's line: its name, its text, and of a cell its own name beside its row's. */
export interface Line {
  readonly line: string | null;
  readonly text: string | null;
  readonly cell?: string;
  readonly slideId: number | null;
  readonly shape: number | null;
}

function pieceAt(pieces: readonly PieceView[], path: readonly number[]): PieceView {
  const [first = 0, ...rest] = path;
  const p = pieces[first];
  if (p === undefined) throw new Error("the slide has no such piece");
  return rest.length === 0 ? p : pieceAt(p.children, rest);
}

const headOf = (p: PieceView): string => {
  const parts = [labelOf(p), ...(p.box === null ? [] : [boxText(p.box)]), ...p.facts.map((f) => f.replace(/: /gu, ", "))];
  const words = ownWords(p);
  return words === null ? parts.join(" · ") : `${parts.join(" · ")}: ${oneLine(words)}`;
};
type Paragraph = PieceView["units"][number]["paragraphs"][number];
const paragraphText = (x: Paragraph): string => pad(x.level - 1, `${x.bullet === null ? "" : `${x.bullet} `}${oneLine(x.text)}`);
const paragraphsOf = (p: PieceView): readonly Paragraph[] => p.units.flatMap((u) => u.paragraphs);
const rowText = (cells: readonly { readonly text: string }[]): string => `| ${cells.map((c) => `${cellText(c.text)} |`).join(" ")}`;

/** A box with all that stands in it, a line each. */
function wholeBox(p: PieceView, depth = 0): string[] {
  return [
    pad(depth, headOf(p)),
    ...(p.chart === null ? [] : linesOfChart(p.chart, depth + 1)),
    ...(ownWords(p) === null ? paragraphsOf(p).map((x) => pad(depth + 1, paragraphText(x))) : []),
    ...(p.table ?? []).map((r) => pad(depth + 1, rowText(r))),
    ...(p.alt === null || p.alt === "" ? [] : [pad(depth + 1, `alt: ${oneLine(p.alt)}`)]),
    ...p.children.flatMap((c) => wholeBox(c, depth + 1)),
  ];
}

const slideHead = (s: SlideView): string =>
  ["# slide", `layout "${s.layout}"`, ...(s.section === null ? [] : [`section "${oneLine(s.section)}"`]), ...(s.hidden ? ["hidden"] : []), ...(s.transition === null ? [] : [`transition ${s.transition}`])].join(" · ");

/** A row's name, as `read` gives it. */
const rowName = (row: readonly { readonly anchor: string }[] | undefined): string | null => (row?.[0] === undefined ? null : `${row[0].anchor}:row`);

/** `whole`: with all that stands in it, as something put in or taken out is said. */
export function lineAt(file: DeckFile, at: Place, whole = false): Line {
  if (at.slide === null) return { line: null, text: null, slideId: null, shape: null };
  const s = linesOf(file).slide(at.slide);
  const slideId = file.side.deck.slides[at.slide]?.key ?? null;
  const notes = (x: { readonly line: string; readonly text: string }): Line => ({ ...x, slideId, shape: null });
  const notesText = s.notes.paragraphs.map(paragraphText);
  if (at.unit === "slide")
    return notes({ line: s.anchor, text: whole ? [slideHead(s), ...s.pieces.flatMap((p) => wholeBox(p)), ...(notesText.length === 0 ? [] : ["notes:", ...notesText.map((l) => pad(1, l))])].join("\n") : slideHead(s) });
  if (at.unit === "notes") return notes({ line: s.notes.anchor, text: notesText.join("\n") });
  if (at.path[0] === -1) {
    const x = s.notes.paragraphs[at.at ?? 0];
    return notes({ line: x?.anchor ?? s.notes.anchor, text: x === undefined ? "" : paragraphText(x) });
  }
  const p = pieceAt(s.pieces, at.path);
  const here = { slideId, shape: p.file.id };
  if (at.unit === "alt") return { line: `${p.anchor}:alt`, text: `alt: ${oneLine(p.alt ?? "")}`, ...here };
  if (at.unit === "chart") return { line: p.anchor, text: p.chart === null ? "" : linesOfChart(p.chart, 0).join("\n"), ...here };
  if (at.unit === "row") {
    const row = p.table?.[at.at ?? 0] ?? [];
    return { line: rowName(row) ?? p.anchor, text: rowText(row), ...here };
  }
  if (at.unit === "column") return { line: p.anchor, text: rowText((p.table ?? []).flatMap((r) => r[at.at ?? 0] ?? [])), ...here };
  if (at.unit === "cell") {
    const [r, c] = at.cell ?? [0, 0];
    const cell = p.table?.[r]?.[c];
    return { line: rowName(p.table?.[r]) ?? p.anchor, text: cell?.text ?? "", ...(cell === undefined ? {} : { cell: cell.anchor }), ...here };
  }
  if (at.unit === "paragraph") {
    const x = paragraphsOf(p)[at.at ?? 0];
    // A box of one paragraph is that paragraph's line.
    return x === undefined || x.anchor === null || ownWords(p) !== null ? { line: p.anchor, text: headOf(p), ...here } : { line: x.anchor, text: paragraphText(x), ...here };
  }
  return { line: p.anchor, text: whole ? wholeBox(p).join("\n") : headOf(p), ...here };
}

/** The line of the same kind that stands before a place, or null for the first. */
export function lineBefore(file: DeckFile, at: Place): string | null {
  const back = (n: number | undefined): number | null => (n === undefined || n === 0 ? null : n - 1);
  if (at.slide === null) return null;
  if (at.unit === "slide") return at.slide === 0 ? null : lineAt(file, { ...at, slide: at.slide - 1 }).line;
  if (at.unit === "box") {
    const n = back(at.path.at(-1));
    return n === null ? null : lineAt(file, { ...at, path: [...at.path.slice(0, -1), n] }).line;
  }
  const n = back(at.at);
  return n === null || at.unit === "column" ? null : lineAt(file, { ...at, at: n }).line;
}
