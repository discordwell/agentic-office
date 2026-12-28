// A table whose body rows are filled by turns, two fills typed on its cells and no column's words saying them
// (states.ts): a row added after its last takes its turn, and a row put in, taken out or moved among them, which leaves
// two alike side by side, is said with the table's line that fills the rows by turns again.
import type { RowNode } from "@agentic-office/service/ao/deck";
import { keyColumn, type Table } from "./row-look.ts";
import { bodyOf, byTurns, hasHeader, rowWide, type Cell, type CodedColumn, type Sides, type Tint } from "./states.ts";
import { numbered, rowIn } from "./table-entries.ts";

type Body = readonly (readonly Cell[])[];

/** The body rows of a table filled by turns; null for any other. */
export function bandsOf(sides: Sides, others: readonly CodedColumn[]): Body | null {
  const body = bodyOf(sides);
  if (body === null || !rowWide(body) || !byTurns(body.map((r) => r[0]?.tint))) return null;
  const t: Table = { piece: sides.piece, body, others };
  return keyColumn(t, body[0]?.length ?? 0) === null ? body : null;
}

const rowWith = (body: Body, anchor: string | null | undefined): readonly Cell[] | undefined =>
  body.find((r) => r.some((x) => x.anchor === anchor));

/** The last row in the other of the two fills than the row `near`, whose turn comes after it. */
export function nextTurn(body: Body, near: RowNode): readonly Cell[] | null {
  const own = rowWith(body, near.cells.find((x) => x.anchor !== null)?.anchor)?.[0]?.tint;
  return own === undefined ? null : (body.findLast((r) => r[0]?.tint.fill !== own.fill) ?? null);
}

/**
 * The line that fills the table's rows by turns again, "" where they still go so or the line asks for fills of its own;
 * `like`: the base's cell each new row looks as, by its line.
 */
export function turnsAgain(sides: Sides, others: readonly CodedColumn[], rows: readonly RowNode[], like: ReadonlyMap<number, string | null>): string {
  const body = bandsOf(sides, others);
  const read = numbered({ base: sides.piece, now: sides.now }, "cell fills ");
  if (body === null || "bad" in read || [...read.is].some(([k, v]) => read.had.get(k) !== v)) return "";
  const head = hasHeader(sides.piece) ? 1 : 0;
  const is = rows.slice(head).map((r): Tint | undefined => rowWith(body, r.cells.find((x) => x.anchor !== null)?.anchor ?? like.get(r.line))?.[0]?.tint);
  const first = is[0];
  const other = body.find((r) => r[0]?.tint.fill !== first?.fill)?.[0]?.tint;
  if (first === undefined || other === undefined || is.every((t, i) => t?.fill === (i % 2 === 0 ? first : other).fill)) return "";
  const turns = is.map((_, i) => `row ${i + 1 + head} ${(i % 2 === 0 ? first : other).fill ?? "none"}`);
  const rest = [...read.had].filter(([k]) => (rowIn(k) ?? -1) < head).map(([k, v]) => `${k} ${v}`);
  const [top, cells] = [rest.filter((e) => e.startsWith("row ")), rest.filter((e) => !e.startsWith("row "))];
  return `to fill its rows by turns again, write \`cell fills ${[...top, ...turns, ...cells].join(", ")}\` on the table's line`;
}
