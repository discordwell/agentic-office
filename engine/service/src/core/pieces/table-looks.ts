// A table's cells against their classes. A column of figures lines up on its right, as ao sets one and a reader
// expects, whatever its class's alignment: its cells neither vote on a class's alignment nor depart from it. A table
// whose every run states one size has that size as its own (the folder shows it as the table line's `text N pt`): its
// cells do not depart from their classes' size one by one; the table departs once, from its body's class.
import type { PieceModel } from "../pml/index.ts";
import type { ClassInfo } from "./classes.ts";
import { isNumber } from "./columns.ts";
import type { Look } from "./looks.ts";
import type { Member } from "./members.ts";
import { plainText } from "./text.ts";

type Table = NonNullable<PieceModel["table"]>;

const figuresCache = new WeakMap<Table, readonly boolean[]>();

/** Each column whose body cells hold figures only, empty cells aside, and at least one does. */
function figureColumns(t: Table): readonly boolean[] {
  const hit = figuresCache.get(t);
  if (hit !== undefined) return hit;
  const body = t.rows.slice(t.flags.firstRow ? 1 : 0);
  const out = t.cols.map((_, c) => {
    const texts = body
      .map((r) => (r.cells[c]?.text.paragraphs.map(plainText).join(" ") ?? "").trim())
      .filter((x) => x !== "");
    return texts.length > 0 && texts.every(isNumber);
  });
  figuresCache.set(t, out);
  return out;
}

const sizeCache = new WeakMap<Table, number | null>();

/** The one size, in points, every run of a table's cells states; null when a run states none or two differ. */
export function tableSize(t: Table): number | null {
  const hit = sizeCache.get(t);
  if (hit !== undefined) return hit;
  const sizes = new Set(
    t.rows.flatMap((r) =>
      r.cells.flatMap((c) =>
        c.text.paragraphs.flatMap((p) =>
          p.runs.flatMap((x) => (x.kind === "text" || x.kind === "field" ? [x.props.size] : [])),
        ),
      ),
    ),
  );
  const [only] = sizes;
  const out = sizes.size === 1 && only !== undefined ? only / 100 : null;
  sizeCache.set(t, out);
  return out;
}

const without = (look: Look, prop: keyof Look): Look => {
  const out: Record<string, unknown> = { ...look };
  delete out[prop];
  return out as Look;
};

/** A member's look as it votes in its class: a cell in a column of figures has no alignment to vote. */
export function votingLook(m: Member, look: Look): Look {
  const t = m.piece?.table;
  if (m.cell === null || t == null || figureColumns(t)[m.cell[1]] !== true) return look;
  return without(look, "align");
}

/** A member's look as it departs from its class: as it votes, and a cell of a table of one size without a size. */
export function departingLook(m: Member, look: Look): Look {
  const t = m.piece?.table;
  const votes = votingLook(m, look);
  return m.cell !== null && t != null && tableSize(t) !== null ? without(votes, "sizePt") : votes;
}

/** The table's own size where it differs from its body's class, with that class; null where it does not. */
export function tableDeparts(
  table: PieceModel,
  cells: readonly Member[],
  classOf: (m: Member) => ClassInfo | undefined,
): { readonly size: number; readonly klass: ClassInfo } | null {
  const size = table.table === null ? null : tableSize(table.table);
  const body = cells.find((m) => m.role === "table.body") ?? cells[0];
  const klass = body === undefined ? undefined : classOf(body);
  const want = klass?.value.sizePt;
  return size === null || klass === undefined || want === undefined || want === size
    ? null
    : { size, klass };
}
