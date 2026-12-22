// The levels a text body's look is taken from, most specific first, for one paragraph level: a placeholder's
// chain through its layout and master placeholders and the master's title or body style; dates, footers, slide
// numbers and headers through p:defaultTextStyle, as Impress does; a free shape through its p:style a:fontRef and
// p:defaultTextStyle, black where that names no colour, as PowerPoint draws it;
// notes through the notes master. A table cell takes its table style's bands, a last column's after a first
// row's, then the master's p:otherStyle, as Impress draws a cell.
import type { PhType } from "@agentic-office/contracts";
import type { Emu } from "@agentic-office/types";
import { layoutOf, masterOf, matchPlaceholder, masterMatch } from "./match.ts";
import { IDENTITY_MAP } from "./masters.ts";
import type {
  ColorMap,
  DeckModel,
  Fill,
  ListStyle,
  ParagraphModel,
  ParaProps,
  PieceModel,
  RunProps,
  SlideModel,
  TableBand,
  TableFlags,
  TextBody,
  ThemeModel,
} from "./model.ts";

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

export interface Level {
  readonly source: LookSource;
  readonly para?: ParaProps;
  /** Run facts at this level; absent: para's a:defRPr. */
  readonly run?: RunProps;
}

export interface Chain {
  readonly levels: readonly Level[];
  readonly theme: ThemeModel;
  readonly map: ColorMap;
  /** A table style the cell names that ppt/tableStyles.xml lacks: what it would set is not computed. */
  readonly missingStyle: string | null;
  readonly body: TextBody;
}

const TITLE: ReadonlySet<PhType> = new Set(["title", "ctrTitle"]);
const FIELDS: ReadonlySet<PhType> = new Set(["dt", "ftr", "sldNum", "hdr"]);

/** The application's own defaults: 18 pt in the body face, tx1, left, no bullet (inferred). */
export const APPLICATION: Level = {
  source: "application",
  para: {
    align: "l",
    rtl: false,
    marL: 0 as Emu,
    indent: 0 as Emu,
    lineSpacing: { pct: 100 },
    before: { pts: 0 },
    after: { pts: 0 },
    bullet: { kind: "none" },
  },
  run: {
    size: 1800,
    font: { theme: "minor", script: "lt" },
    bold: false,
    italic: false,
    caps: "none",
    color: { slot: "tx1", mods: [] },
  },
};

/** A free shape's text where the presentation's text style stands and names no colour: PowerPoint draws it black. */
const UNCOLOURED: Level = {
  source: "presentation",
  run: { color: { rgb: "000000", mods: [] } },
};

/** A list style's entries for a level: a:lvlNpPr, then a:defPPr. */
function listLevels(
  source: LookSource,
  list: ListStyle | null | undefined,
  level: number,
): Level[] {
  if (list == null) return [];
  return [list.get(level), list.get(0)].flatMap((para) =>
    para === undefined ? [] : [{ source, para }],
  );
}

export function pieceAt(pieces: readonly PieceModel[], path: readonly number[]): PieceModel | null {
  let list = pieces;
  let p: PieceModel | null = null;
  for (const i of path) {
    p = list[i] ?? null;
    if (p === null) return null;
    list = p.children;
  }
  return p;
}

function placeholderLevels(
  deck: DeckModel,
  slide: SlideModel,
  piece: PieceModel,
  level: number,
): Level[] {
  const ph = piece.placeholder;
  if (ph === null) return [];
  const master = masterOf(deck, slide);
  const m = matchPlaceholder(layoutOf(deck, slide), master, ph);
  const type = m.layout?.type ?? ph.type;
  const style = FIELDS.has(type)
    ? null
    : TITLE.has(type)
      ? master?.txStyles.title
      : master?.txStyles.body;
  return [
    ...listLevels("layout", m.layout?.lstStyle, level),
    ...listLevels("master_placeholder", m.master?.lstStyle, level),
    ...listLevels("master_style", style, level),
    ...listLevels("presentation", deck.defaultTextStyle, level),
  ];
}

function shapeStyleLevel(piece: PieceModel): Level[] {
  const s = piece.style;
  if (s === null || (s.font === null && s.fontColor === null)) return [];
  return [
    {
      source: "shape_style",
      run: {
        ...(s.font === null ? {} : { font: { theme: s.font, script: "lt" as const } }),
        ...(s.fontColor === null ? {} : { color: s.fontColor }),
      },
    },
  ];
}

/** Where a cell sits: on which edges, and its place among the banded rows and columns. */
interface CellAt {
  readonly top: boolean;
  readonly bottom: boolean;
  readonly left: boolean;
  readonly right: boolean;
  /** A row or column between the first and last ones the flags set apart, and whether it is the second of a pair. */
  readonly bandedRow: boolean;
  readonly evenRow: boolean;
  readonly bandedCol: boolean;
  readonly evenCol: boolean;
}

/** What of a table its bands go by: its flags, and how many rows and cells it has. */
export type Banded = Pick<NonNullable<PieceModel["table"]>, "flags" | "cols"> & {
  readonly rows: readonly { readonly cells: readonly unknown[] }[];
};

function cellAt(table: Banded, r: number, c: number): CellAt {
  const f = table.flags;
  const rows = table.rows.length;
  const cols = table.rows[r]?.cells.length ?? table.cols.length;
  const [top, bottom, left, right] = [r === 0, r === rows - 1, c === 0, c === cols - 1];
  return {
    top,
    bottom,
    left,
    right,
    bandedRow: !(f.firstRow && top) && !(f.lastRow && bottom),
    evenRow: (r - (f.firstRow ? 1 : 0)) % 2 === 1,
    bandedCol: !(f.firstCol && left) && !(f.lastCol && right),
    evenCol: (c - (f.firstCol ? 1 : 0)) % 2 === 1,
  };
}

type Applies = (f: TableFlags, at: CellAt) => boolean;
/** The bands after the whole table's, in the order they apply: a later one sets over an earlier one. */
const BANDS: readonly (readonly [TableBand, Applies])[] = [
  ["band1H", (f, at) => f.bandRow && at.bandedRow && !at.evenRow],
  ["band2H", (f, at) => f.bandRow && at.bandedRow && at.evenRow],
  ["band1V", (f, at) => f.bandCol && at.bandedCol && !at.evenCol],
  ["band2V", (f, at) => f.bandCol && at.bandedCol && at.evenCol],
  ["firstRow", (f, at) => f.firstRow && at.top],
  ["lastRow", (f, at) => f.lastRow && at.bottom],
  ["firstCol", (f, at) => f.firstCol && at.left],
  ["lastCol", (f, at) => f.lastCol && at.right],
  ["nwCell", (f, at) => f.firstRow && f.firstCol && at.top && at.left],
  ["neCell", (f, at) => f.firstRow && f.lastCol && at.top && at.right],
  ["swCell", (f, at) => f.lastRow && f.firstCol && at.bottom && at.left],
  ["seCell", (f, at) => f.lastRow && f.lastCol && at.bottom && at.right],
];

/** The bands of a table style that reach cell (r, c), lowest first, by the table's flags. */
export function bandsOf(table: Banded, r: number, c: number): TableBand[] {
  const at = cellAt(table, r, c);
  return ["wholeTbl", ...BANDS.filter(([, applies]) => applies(table.flags, at)).map(([b]) => b)];
}

/** What a table's style gives the words of cell (r, c), or null where the deck does not hold the style. */
export function styleRun(
  deck: DeckModel,
  table: Banded & { readonly style: string | null },
  r: number,
  c: number,
): RunProps | null {
  const style = deck.tableStyles.styles.get((table.style ?? "").toUpperCase());
  if (style === undefined) return null;
  const run: { -readonly [K in keyof RunProps]: RunProps[K] } = {};
  for (const band of bandsOf(table, r, c)) {
    const b = style.bands.get(band);
    if (b === undefined) continue;
    if (b.bold !== null) run.bold = b.bold;
    if (b.italic !== null) run.italic = b.italic;
    if (b.font !== null)
      run.font = "theme" in b.font ? { theme: b.font.theme, script: "lt" } : b.font;
    if (b.color !== null) run.color = b.color;
  }
  return run;
}

const isClear = (f: Fill): boolean => f === "none" || f === "inherited";

/**
 * The fill cell (r, c) of a table draws: its own, else the last its style's bands give it, else the table's own or its
 * style's behind the cells; "none" where the slide shows through. Null where the deck does not hold the style that
 * would say.
 */
export function drawnFill(
  deck: DeckModel,
  table: NonNullable<PieceModel["table"]>,
  r: number,
  c: number,
): Fill | null {
  const own = table.rows[r]?.cells[c]?.fill ?? "inherited";
  const style = deck.tableStyles.styles.get((table.style ?? "").toUpperCase());
  if (own === "inherited" && style === undefined && table.style !== null) return null;
  const given = bandsOf(table, r, c).flatMap((b) => style?.fills.get(b) ?? []).at(-1);
  const top = own === "inherited" ? (given ?? own) : own;
  return [top, table.fill, style?.back ?? "none"].find((f) => !isClear(f)) ?? "none";
}

function tableLevel(
  deck: DeckModel,
  piece: PieceModel,
  r: number,
  c: number,
): { levels: Level[]; missing: string | null } {
  if (piece.table == null || piece.table.style === null) return { levels: [], missing: null };
  const run = styleRun(deck, piece.table, r, c);
  return run === null
    ? { levels: [], missing: piece.table.style }
    : { levels: [{ source: "table_style", run }], missing: null };
}

function colorMap(deck: DeckModel, slide: SlideModel): ColorMap {
  return (
    slide.clrMapOvr ??
    layoutOf(deck, slide)?.clrMapOvr ??
    masterOf(deck, slide)?.clrMap ??
    IDENTITY_MAP
  );
}

function notesChain(
  deck: DeckModel,
  slide: SlideModel,
  level: number,
): (Omit<Chain, "levels"> & { tail: Level[] }) | null {
  const body = slide.notes?.body ?? null;
  const nm = deck.notesMaster;
  const master = masterOf(deck, slide);
  if (body === null) return null;
  // A deck that lacks its notes master: its notes take the presentation's text style in the slide's theme.
  if (nm === null) {
    if (master === null) return null;
    const tail = listLevels("presentation", deck.defaultTextStyle, level);
    return { theme: master.theme, map: master.clrMap, missingStyle: null, body, tail };
  }
  return {
    theme: nm.theme,
    map: nm.clrMap,
    missingStyle: null,
    body,
    tail: [
      ...listLevels("master_placeholder", masterMatch(nm, "body")?.lstStyle, level),
      ...listLevels("master_style", nm.body, level),
      ...listLevels("presentation", deck.defaultTextStyle, level),
    ],
  };
}

function bodyAt(piece: PieceModel, at: TextAt): TextBody | null {
  if ("notes" in at) return null;
  if (at.cell === undefined) return piece.text;
  return piece.table?.rows[at.cell[0]]?.cells[at.cell[1]]?.text ?? null;
}

/** The text body at `at` and the levels its paragraph's look comes from, steps 3 on, with its theme and map. */
export function tailOf(
  deck: DeckModel,
  slide: SlideModel,
  at: TextAt,
  level: number,
): (Omit<Chain, "levels"> & { tail: Level[] }) | null {
  if ("notes" in at) return notesChain(deck, slide, level);
  const piece = pieceAt(slide.pieces, at.piece);
  const body = piece === null ? null : bodyAt(piece, at);
  const master = masterOf(deck, slide);
  if (piece === null || body === null || master === null) return null;
  const base = { theme: master.theme, map: colorMap(deck, slide), body };
  if (at.cell !== undefined) {
    const t = tableLevel(deck, piece, at.cell[0], at.cell[1]);
    const other = listLevels("master_style", master.txStyles.other, level);
    return {
      ...base,
      missingStyle: t.missing,
      tail: [...t.levels, ...other, ...listLevels("presentation", deck.defaultTextStyle, level)],
    };
  }
  if (piece.placeholder !== null)
    return { ...base, missingStyle: null, tail: placeholderLevels(deck, slide, piece, level) };
  const own = [...shapeStyleLevel(piece), ...listLevels("presentation", deck.defaultTextStyle, level)];
  return {
    ...base,
    missingStyle: null,
    tail: deck.defaultTextStyle === null ? own : [...own, UNCOLOURED],
  };
}

/** Step 2: the body's own list style at a level. */
export const bodyLevels = (body: TextBody, level: number): Level[] =>
  listLevels("shape", body.lstStyle, level);

/** Steps 1 and 2: the run or paragraph itself, then the body's own list style at the paragraph's level. */
export function headOf(body: TextBody, p: ParagraphModel, run: RunProps | null): Level[] {
  return [{ source: "run", para: p.props, ...(run === null ? {} : { run }) }, ...bodyLevels(body, p.level)];
}
