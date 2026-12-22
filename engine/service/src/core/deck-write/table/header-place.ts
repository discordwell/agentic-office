// A table's header row moved down, or another row moved above it: the row now first is the one the table marks as its
// header, which its style draws so, and it takes the old one's own colours and weight cell by cell, the old one taking
// most body rows have. Left on its cells, a header's own fill would stay in the body under words the style colours for
// the body, and the new header would have none.
import type { OpId } from "@agentic-office/types";
import type { PieceModel, SlideModel } from "../../pml/index.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { RPR_ATTRS, withAttr, type El } from "../el.ts";
import type { DeckWork } from "../work.ts";
import { cellIn, coloursOf, PLAIN, type CellColours } from "./cell-colours.ts";
import type * as G from "./grid.ts";
import { cellLookAt } from "./look.ts";
import { cellEdited, declarationsAt, onText } from "./text-size.ts";

interface Edited {
  readonly grid: G.Grid;
  readonly slide: SlideModel;
  readonly piece: PieceModel;
  readonly path: readonly number[];
  readonly t: XmlTokens;
  readonly a: string;
  readonly op: OpId;
  readonly header: boolean | null;
}

const boldOf = (el: El): string | null => el.attrs.find(([n]) => n === "b")?.[1] ?? null;
const bolded = (el: El, b: string | null): El => withAttr(el, "b", b, RPR_ATTRS);

/** The weight every run of a cell states, null where none states one; undefined where they differ. */
function weightOf(xml: string, a: string, declared: string): string | null | undefined {
  const seen = new Set<string | null>();
  cellEdited(xml, declared, (t) =>
    onText(t, a, (el) => {
      if (el.qname === `${a}rPr`) seen.add(boldOf(el));
      return el;
    }),
  );
  return seen.size > 1 ? undefined : ([...seen][0] ?? null);
}

type Rows = NonNullable<PieceModel["table"]>["rows"];

/** The own colours most body rows give all of their cells; none where most give them none, or cells of one row differ. */
function bodyColours(t: XmlTokens, rows: Rows): CellColours {
  const seen = new Map<string, { readonly colours: CellColours; readonly rows: number }>();
  for (const row of rows.slice(1)) {
    const all = row.cells.map((c) => coloursOf(cellLookAt(t, c)));
    const alike = new Set(all.map((x) => JSON.stringify(x))).size === 1;
    const colours = (alike ? all[0] : undefined) ?? PLAIN;
    const key = JSON.stringify(colours);
    seen.set(key, { colours, rows: (seen.get(key)?.rows ?? 0) + 1 });
  }
  return [...seen.values()].sort((x, y) => y.rows - x.rows)[0]?.colours ?? PLAIN;
}

/** The colours and the weight one row's cells take, by column. */
interface Dress {
  readonly colours: (column: number) => CellColours;
  readonly weights: readonly (string | null | undefined)[];
}

export function headerInPlace(w: DeckWork, h: Edited): void {
  const table = h.piece.table;
  const [first, from] = [h.grid.rows[0], h.grid.rows[0]?.origin];
  const old = h.grid.rows.find((r) => r.origin === 0);
  if (table?.flags.firstRow !== true || h.header === false) return;
  if (first === undefined || old === undefined || from == null || from === 0) return;
  const declared = declarationsAt(h.t, h.piece.src.token);
  const weights = (row: G.GridRow): Dress["weights"] => row.cells.map((c) => weightOf(c.xml, h.a, declared));
  const [head, body] = [weights(old), weights(first)];
  const usual = bodyColours(h.t, table.rows);
  const headed = (c: number): CellColours => {
    const cell = table.rows[0]?.cells[c];
    return cell === undefined ? PLAIN : coloursOf(cellLookAt(h.t, cell));
  };
  const dress = (row: G.GridRow, had: Dress["weights"], as: Dress): void =>
    row.cells.forEach((cell, c) => {
      if (cell.origin === null) return;
      const [was, b] = [had[c], as.weights[c]];
      const inked = cellIn(cell.xml, h.a, declared, as.colours(c));
      const xml =
        b === undefined || was === undefined || b === was
          ? inked
          : cellEdited(inked, declared, (t) => onText(t, h.a, (el) => bolded(el, b)));
      if (xml === cell.xml) return;
      row.cells[c] = { ...cell, xml };
      const anchor = w.bound.anchorOf(h.slide.key, "cell", [...h.path, ...cell.origin]);
      if (anchor !== null) w.declare({ op: h.op, anchor, kind: "cell", text: null, box: null });
    });
  dress(first, body, { colours: headed, weights: head });
  dress(old, head, { colours: () => usual, weights: body });
}
