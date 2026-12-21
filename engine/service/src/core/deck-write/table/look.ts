// The look a new table takes: the deck's own table style where its tables or ppt/tableStyles.xml give one the part
// defines, its band flags, and the cells of the deck's first table in that style, whose paragraph and cell properties
// each new cell copies; else a style built from the theme's colours (style.ts). A style id the part does not define,
// such as PowerPoint's built-in GUIDs, is never taken: no reader here can say what it draws.
import type { Emu, PartName } from "@agentic-office/types";
import { prefixFor } from "../../deck-refs/run-rels.ts";
import { relationshipsOf } from "../../opc/index.ts";
import type { PieceModel, SlideModel, TableCell } from "../../pml/index.ts";
import { A, kid } from "../../pml/xml.ts";
import { elementRange } from "../../xml/access.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { FILLS, readEl, withKid, writeEl, type El } from "../el.ts";
import { onRuns, readPara, type Para } from "../para.ts";
import { relType } from "../parts.ts";
import type { DeckWork } from "../work.ts";
import { isNumber } from "../../pieces/columns.ts";
import { THEME_STYLE_ID } from "./style.ts";

/** One cell's look to copy: its first paragraph, its look on its runs, its body's properties and its own a:tcPr, as written. */
export interface CellLook {
  readonly para: Para | null;
  readonly bodyPr: string | null;
  readonly lstStyle: string | null;
  readonly tcPr: string | null;
  /** Its a:tcPr with no fill of its own, so the table's style fills it. */
  readonly bare: string | null;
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
}

function tablesOf(pieces: readonly PieceModel[], slide: SlideModel, out: Found[]): Found[] {
  for (const p of pieces) {
    if (p.table !== null && !p.alternate) out.push({ piece: p, slide });
    tablesOf(p.children, slide, out);
  }
  return out;
}

/** The style most of the deck's tables name that the part defines, with the first table in it. */
function deckTable(w: DeckWork): Found | null {
  const defined = w.state.deck.tableStyles.styles;
  const all = w.state.deck.slides
    .flatMap((s) => tablesOf(s.pieces, s, []))
    .filter((f) => f.piece.table?.style != null && defined.has(f.piece.table.style.toUpperCase()));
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
    bare: pr === undefined ? null : writeEl(withKid(readEl(t, pr), FILLS, A, null, [])),
  };
}

const inkless = (e: El | null): El | null => (e === null ? null : withKid(e, FILLS, A, null, []));

/**
 * The plain look: the cell's with no fill of its own and no colour of its words' own, so the table's style gives both
 * and words set pale for the cell's own fill never land on the style's.
 */
export function plainLook(look: CellLook): CellLook {
  const p = look.para;
  const para =
    p === null
      ? null
      : {
          ...p,
          items: p.items.map((x) => (x.kind === "run" ? { ...x, rPr: inkless(x.rPr), raw: null } : x)),
          end: inkless(p.end),
        };
  return { ...look, tcPr: look.bare, para };
}

const plain = (c: TableCell): string =>
  c.text.paragraphs
    .flatMap((x) => x.runs.map((r) => (r.kind === "text" ? r.text : "")))
    .join("")
    .trim();

/** Whether the deck's table aligns its figures right: its first column of figures' first cell, else its first cell. */
function figuresRight(body: readonly { readonly cells: readonly TableCell[] }[]): boolean {
  const width = body[0]?.cells.length ?? 0;
  const figures = [...Array(width).keys()].find((c) => {
    const texts = body
      .map((r) => (r.cells[c] === undefined ? "" : plain(r.cells[c])))
      .filter((t) => t !== "");
    return texts.length > 0 && texts.every(isNumber);
  });
  const cell = body[0]?.cells[figures ?? 0];
  return cell?.text.paragraphs[0]?.props.align === "r";
}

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
    const src = w.plan.tokens(found.slide.part);
    const same = prefixFor(src, A) === prefixFor(t, A);
    const rows = found.piece.table.rows;
    const first = found.piece.table.flags.firstRow ? rows[0] : undefined;
    const body = rows.slice(found.piece.table.flags.firstRow ? 1 : 0, 3);
    const look = (r: (typeof rows)[number] | undefined): CellLook | null => {
      const c = r?.cells[0];
      return c === undefined || !same ? null : cellLookAt(src, c);
    };
    return {
      styleId: found.piece.table.style ?? "",
      flags: flagsOf(found.piece, header),
      header: header ? look(first ?? rows[0]) : null,
      body: body.flatMap((r) => look(r) ?? []),
      rowH: (Math.min(...rows.map((r) => r.h)) || null) as Emu | null,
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
    figuresRight: true,
    part,
    write: own === null && !w.state.deck.tableStyles.styles.has(THEME_STYLE_ID.toUpperCase()),
  };
}
