// The look a new table takes: the deck's own table style where its tables or ppt/tableStyles.xml give one the part
// defines, its band flags, and the cells of the deck's first table in that style, whose paragraph and cell properties
// each new cell copies; else a style built from the theme's colours (style.ts). A style id the part does not define,
// such as PowerPoint's built-in GUIDs, is taken only where the table's cells fill themselves: what it draws otherwise
// no reader here can say.
import type { Emu, PartName } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { relationshipsOf } from "../../opc/index.ts";
import type { PieceModel, SlideModel, TableCell } from "../../pml/index.ts";
import { A, kid } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { attrOf, FILLS, PPR_ATTRS, readEl, RPR_ATTRS, withAttr, type El } from "../el.ts";
import { onRuns, readPara, type Para } from "../para.ts";
import { relType } from "../parts.ts";
import type { DeckWork } from "../work.ts";
import { numberColumns } from "./cells.ts";
import { madeInRoom } from "./room.ts";
import { ownStyle, THEME_STYLE_ID } from "../../pieces/own-tables.ts";

/** One cell's look to copy: its first paragraph, its look on its runs, its body's properties and its own a:tcPr, as written. */
export interface CellLook {
  readonly para: Para | null;
  readonly bodyPr: string | null;
  readonly lstStyle: string | null;
  readonly tcPr: string | null;
  /** Its a:tcPr read, whose fill cell-colours.ts takes and sets. */
  readonly props: El | null;
}
export interface TableLook {
  readonly styleId: string;
  /** The a:tblPr band flags, as attributes. */
  readonly flags: string;
  readonly header: CellLook | null;
  /** The body rows' looks, cycled, so a table whose cells set their own fills keeps its bands. */
  readonly body: readonly CellLook[];
  /** The smallest row height the deck's table keeps; null for none. */
  readonly rowH: Emu | null;
  /** The table's words and rows grow into the room it has: no table of the deck sets a size to keep (room.ts). */
  readonly grows: boolean;
  /**
   * Whether a column of figures is aligned right: as the deck's table aligns its own figures, or, with none, its
   * cells; true for a deck with no table.
   */
  readonly figuresRight: boolean;
  /** ppt/tableStyles.xml, or null when the deck has none; `write` when the style must be written there. */
  readonly part: PartName | null;
  readonly write: boolean;
}

interface Found {
  readonly piece: PieceModel;
  readonly slide: SlideModel;
  /** Its slide's markup. */
  readonly t: XmlTokens;
  /** It is on a slide of this deck, not of the one this deck was made in the look of. */
  readonly own: boolean;
}

function tablesOf(pieces: readonly PieceModel[], on: Omit<Found, "piece">, out: Found[]): Found[] {
  for (const p of pieces) {
    if (p.table !== null && !p.alternate) out.push({ ...on, piece: p });
    tablesOf(p.children, on, out);
  }
  return out;
}

/** Every table of the deck, or where it has none, of the deck it was made in the look of. */
function tablesSeen(w: DeckWork): Found[] {
  const own = w.state.deck.slides.flatMap((slide) => tablesOf(slide.pieces, { slide, t: w.plan.tokens(slide.part), own: true }, []));
  const like = own.length > 0 ? null : (w.ctx.like?.() ?? null);
  return like === null ? own : like.deck.slides.flatMap((slide) => tablesOf(slide.pieces, { slide, t: like.tokens(slide.part), own: false }, []));
}

/** Whether each cell a new table copies the look of fills itself, so that the style behind it draws nothing there. */
function fillsItself(f: Found): boolean {
  const cells = (f.piece.table?.rows ?? []).slice(0, COPIED_ROWS).flatMap((r) => r.cells);
  return cells.every((c) => {
    const pr = kid(f.t, c.src.token, "tcPr", A);
    return pr !== undefined && FILLS.some((name) => kid(f.t, pr, name, A) !== undefined);
  });
}

/** The rows of the deck's table whose looks a new table takes: its first, and two under it. */
const COPIED_ROWS = 3;

/** The style most of the deck's tables name that the part defines or their cells need not, with the first table in it. */
function deckTable(w: DeckWork): Found | null {
  const defined = w.state.deck.tableStyles.styles;
  const all = tablesSeen(w).filter(
    (f) => f.piece.table?.style != null && (defined.has(f.piece.table.style.toUpperCase()) || fillsItself(f)),
  );
  const count = new Map<string, number>();
  for (const f of all) {
    const id = f.piece.table?.style?.toUpperCase() ?? "";
    count.set(id, (count.get(id) ?? 0) + 1);
  }
  const top = [...count].sort((a, b) => b[1] - a[1])[0]?.[0];
  return all.find((f) => f.piece.table?.style?.toUpperCase() === top) ?? null;
}

const raw = (t: XmlTokens, i: number | undefined): string | null => {
  if (i === undefined) return null;
  const r = elementRange(t, i);
  return t.source.slice(r.from, r.to);
};

export function cellLookAt(t: XmlTokens, cell: TableCell): CellLook {
  const tc = cell.src.token;
  const body = kid(t, tc, "txBody", A);
  const p = body === undefined ? undefined : kid(t, body, "p", A);
  const pr = kid(t, tc, "tcPr", A);
  return {
    para: p === undefined ? null : onRuns(readPara(t, p)),
    bodyPr: body === undefined ? null : raw(t, kid(t, body, "bodyPr", A)),
    lstStyle: body === undefined ? null : raw(t, kid(t, body, "lstStyle", A)),
    tcPr: raw(t, pr),
    props: pr === undefined ? null : readEl(t, pr),
  };
}

const plain = (c: TableCell): string =>
  c.text.paragraphs
    .flatMap((x) => x.runs.map((r) => (r.kind === "text" ? r.text : "")))
    .join("")
    .trim();

type Body = readonly { readonly cells: readonly TableCell[] }[];

/** The first column of figures (`true`), or the first that holds words (`false`); undefined for none. */
function columnOf(body: Body, figures: boolean): number | undefined {
  const texts = body.map((r) => r.cells.map(plain));
  const right = numberColumns(texts, false);
  const c = right.findIndex((n, k) => n === figures && texts.some((r) => (r[k] ?? "") !== ""));
  return c < 0 ? undefined : c;
}

/** Whether a new table aligns its figures right: as the deck's table does its first column of them, else yes. */
function figuresRight(body: Body): boolean {
  const c = columnOf(body, true);
  return c === undefined || body[0]?.cells[c]?.text.paragraphs[0]?.props.align === "r";
}

/** A column of figures' look taken by one of words: not aligned right. */
const wordsLook = (l: CellLook): CellLook =>
  l.para?.pPr == null || attrOf(l.para.pPr, "algn") !== "r"
    ? l
    : { ...l, para: { ...l.para, pPr: withAttr(l.para.pPr, "algn", null, PPR_ATTRS) } };

/** The look with no text size of its own: the size a new table grew to is that table's, not the next one's. */
const unsized = (l: CellLook): CellLook => {
  if (l.para === null) return l;
  const bare = (el: El | null): El | null => (el === null ? null : withAttr(el, "sz", null, RPR_ATTRS));
  const items = l.para.items.map((x) => (x.kind === "run" ? { ...x, rPr: bare(x.rPr) } : x));
  return { ...l, para: { ...l.para, items, end: bare(l.para.end) } };
};

const FLAGS = ["firstRow", "firstCol", "lastRow", "lastCol", "bandRow", "bandCol"] as const;

function flagsOf(piece: PieceModel, header: boolean): string {
  const f = piece.table?.flags;
  return FLAGS.filter((k) => (k === "firstRow" ? header : (f?.[k] ?? false)))
    .map((k) => ` ${k}="1"`)
    .join("");
}

/** ppt/tableStyles.xml, by the presentation's relationship. */
export function tableStylesPart(w: DeckWork): PartName | null {
  const r = relationshipsOf(w.state.doc, w.state.deck.part).find(
    (x) => x.type === relType("tableStyles"),
  );
  return r?.part ?? null;
}

/** The style ppt/tableStyles.xml defines and names as its default, else its first. */
function partStyle(w: DeckWork): string | null {
  const ts = w.state.deck.tableStyles;
  if (ts.def !== null && ts.styles.has(ts.def.toUpperCase())) return ts.def;
  return [...ts.styles.values()][0]?.id ?? null;
}

/** The look of a new table on `slide`, `header` saying whether its first row is a header. */
export function tableLook(w: DeckWork, slide: SlideModel, header: boolean): TableLook {
  const part = tableStylesPart(w);
  const found = deckTable(w);
  const t = w.plan.tokens(slide.part);
  if (found !== null && found.piece.table !== null) {
    const src = found.t;
    const same = prefixFor(src, A) === prefixFor(t, A);
    const rows = found.piece.table.rows;
    const first = found.piece.table.flags.firstRow ? rows[0] : undefined;
    const body = rows.slice(found.piece.table.flags.firstRow ? 1 : 0, COPIED_ROWS);
    // A column of words gives each cell its look: one of figures is aligned right, which a new column of words is not.
    const words = columnOf(rows.slice(found.piece.table.flags.firstRow ? 1 : 0), false);
    const grows = found.own && madeInRoom(w, found.slide, found.piece);
    const look = (r: (typeof rows)[number] | undefined): CellLook | null => {
      const c = r?.cells[words ?? 0];
      if (c === undefined || !same) return null;
      const l = words === undefined ? wordsLook(cellLookAt(src, c)) : cellLookAt(src, c);
      return grows ? unsized(l) : l;
    };
    return {
      styleId: found.piece.table.style ?? "",
      flags: flagsOf(found.piece, header),
      header: header ? look(first ?? rows[0]) : null,
      body: body.flatMap((r) => look(r) ?? []),
      rowH: grows ? null : ((Math.min(...rows.map((r) => r.h)) || null) as Emu | null),
      grows,
      figuresRight: figuresRight(rows.slice(found.piece.table.flags.firstRow ? 1 : 0)),
      part,
      write: false,
    };
  }
  const own = partStyle(w);
  return {
    styleId: own ?? THEME_STYLE_ID,
    flags: `${header ? ' firstRow="1"' : ""} bandRow="1"`,
    header: null,
    body: [],
    rowH: null,
    grows: own === null || ownStyle(own),
    figuresRight: true,
    part,
    write: own === null && !w.state.deck.tableStyles.styles.has(THEME_STYLE_ID.toUpperCase()),
  };
}
