// Where a slide's text gets its look, written from ECMA-376 Part 1's PresentationML and DrawingML text-style
// sections, never from core/pml. A text body's chain is a list of sources, first that states
// a property wins: the run, the shape's own list style, then by the body's kind the matched layout and master
// placeholders and the master's text style, the shape's p:style, the table style's band, the presentation's
// p:defaultTextStyle, and the application's defaults.
import type { PhType } from "@agentic-office/contracts";
import type {
  DeckRead,
  LayoutRead,
  ListStyle,
  MasterRead,
  ParagraphRead,
  ParaProps,
  PieceRead,
  SlideRead,
  TextBodyRead,
  ThemeRead,
} from "../reader/index.ts";

/** A text body: a piece by its spTree path, a cell of a table piece, or the slide's notes. */
export type TextAt =
  | { readonly piece: readonly number[]; readonly cell?: readonly [row: number, col: number] }
  | { readonly notes: true };

export type LookSource =
  | "run"
  | "shape"
  | "layout"
  | "master_placeholder"
  | "master_style"
  | "shape_style"
  | "table_style"
  | "presentation"
  | "application";

/** One step of a chain: the level's paragraph properties it states, if any. */
export interface Step {
  readonly source: LookSource;
  readonly props: (level: number) => ParaProps | undefined;
}

export interface Chain {
  readonly kind: "content" | "footer" | "free" | "cell" | "notes";
  readonly body: TextBodyRead;
  readonly piece: PieceRead;
  /** The run's own source is left out: run.ts reads the run first. */
  readonly steps: readonly Step[];
  readonly theme: ThemeRead | null;
  readonly master: MasterRead | null;
  readonly layout: LayoutRead | null;
}

const FOOTERS = new Set<PhType>(["dt", "ftr", "sldNum", "hdr"]);
const TITLES = new Set<PhType>(["title", "ctrTitle"]);
/** A layout placeholder of these types matches the master's body. */
const AS_BODY = new Set<PhType>([
  "subTitle",
  "obj",
  "chart",
  "tbl",
  "pic",
  "dgm",
  "media",
  "body",
  "clipArt",
]);

export function pieceAt(
  pieces: readonly PieceRead[],
  path: readonly number[],
): PieceRead | undefined {
  let list = pieces;
  let hit: PieceRead | undefined;
  for (const i of path) {
    hit = list[i];
    if (hit === undefined) return undefined;
    list = hit.children;
  }
  return hit;
}

/** The pieces that enclose the one at `path`, outermost first. */
export function groupsAt(pieces: readonly PieceRead[], path: readonly number[]): PieceRead[] {
  return path.slice(0, -1).flatMap((_, i) => {
    const g = pieceAt(pieces, path.slice(0, i + 1));
    return g === undefined ? [] : [g];
  });
}

export function masterOf(deck: DeckRead, slide: SlideRead): MasterRead | null {
  return deck.masters.find((m) => m.part === slide.master) ?? null;
}

export function layoutOf(deck: DeckRead, slide: SlideRead): LayoutRead | null {
  return masterOf(deck, slide)?.layouts.find((l) => l.part === slide.layout) ?? null;
}

const placeholders = (pieces: readonly PieceRead[]): PieceRead[] =>
  pieces.flatMap((p) => (p.placeholder === null ? placeholders(p.children) : [p]));

/** The layout placeholder with the same idx; with no idx match, the one of the same type. */
export function layoutMatch(
  layout: LayoutRead | null,
  ph: NonNullable<PieceRead["placeholder"]>,
): PieceRead | null {
  const all = placeholders(layout?.pieces ?? []);
  return (
    all.find((p) => p.placeholder?.idx === ph.idx) ??
    all.find((p) => p.placeholder?.type === ph.type) ??
    null
  );
}

const masterType = (t: PhType): PhType =>
  t === "ctrTitle" ? "title" : AS_BODY.has(t) ? "body" : t;

/** The master placeholder of the layout placeholder's type, with ctrTitle as title and the content types as body. */
export function masterMatch(master: MasterRead | null, type: PhType): PieceRead | null {
  const want = masterType(type);
  return (
    placeholders(master?.pieces ?? []).find(
      (p) => masterType(p.placeholder?.type ?? "obj") === want,
    ) ?? null
  );
}

/** A list style's level, or its a:defPPr for a level it does not state (inferred: PowerPoint writes defPPr alone). */
export function atLevel(style: ListStyle | null | undefined, level: number): ParaProps | undefined {
  if (style === null || style === undefined) return undefined;
  return style.get(level) ?? style.get(0);
}

const fromStyle = (source: LookSource, style: () => ListStyle | null | undefined): Step => ({
  source,
  props: (level) => atLevel(style(), level),
});

function placeholderSteps(
  deck: DeckRead,
  slide: SlideRead,
  piece: PieceRead,
  footer: boolean,
): Step[] {
  const master = masterOf(deck, slide);
  const ph = piece.placeholder;
  if (ph === null) return [];
  const lay = layoutMatch(layoutOf(deck, slide), ph);
  const mph = masterMatch(master, lay?.placeholder?.type ?? ph.type);
  const style = TITLES.has(mph?.placeholder?.type ?? masterType(ph.type))
    ? master?.txStyles.title
    : master?.txStyles.body;
  return [
    fromStyle("layout", () => lay?.text?.lstStyle),
    fromStyle("master_placeholder", () => mph?.text?.lstStyle),
    ...(footer ? [] : [fromStyle("master_style", () => style)]),
  ];
}

/** The chain of one text body; null when `at` names no text body. */
export function chainOf(deck: DeckRead, slide: SlideRead, at: TextAt): Chain | null {
  const presentation = fromStyle("presentation", () => deck.defaultTextStyle);
  if ("notes" in at) {
    const nm = deck.notesMaster;
    const piece = slide.notes?.pieces.find((p) => p.placeholder?.type === "body");
    if (piece?.text === null || piece === undefined) return null;
    const mph = placeholders(nm?.pieces ?? []).find((p) => p.placeholder?.type === "body");
    return {
      kind: "notes",
      body: piece.text,
      piece,
      steps: [
        fromStyle("shape", () => piece.text?.lstStyle),
        fromStyle("master_placeholder", () => mph?.text?.lstStyle),
        fromStyle("master_style", () => nm?.style),
        presentation,
      ],
      theme: nm?.theme ?? masterOf(deck, slide)?.theme ?? null,
      master: null,
      layout: null,
    };
  }
  const piece = pieceAt(slide.pieces, at.piece);
  if (piece === undefined) return null;
  const master = masterOf(deck, slide);
  const base = { piece, theme: master?.theme ?? null, master, layout: layoutOf(deck, slide) };
  if (at.cell !== undefined) {
    const cell = piece.table?.rows[at.cell[0]]?.cells[at.cell[1]];
    if (cell?.text === null || cell === undefined) return null;
    const body = cell.text;
    return {
      ...base,
      kind: "cell",
      body,
      steps: [fromStyle("shape", () => body.lstStyle), presentation],
    };
  }
  if (piece.text === null) return null;
  const body = piece.text;
  const own = fromStyle("shape", () => body.lstStyle);
  if (piece.placeholder === null)
    return { ...base, kind: "free", body, steps: [own, presentation] };
  const footer = FOOTERS.has(piece.placeholder.type);
  return {
    ...base,
    kind: footer ? "footer" : "content",
    body,
    steps: [own, ...placeholderSteps(deck, slide, piece, footer), presentation],
  };
}

export function paragraphOf(chain: Chain, paragraph: number): ParagraphRead | undefined {
  return chain.body.paragraphs[paragraph];
}
